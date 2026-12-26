import { renderSignature } from './engine';
import { decodeBase64, encodeBase64 } from './base64';
import type { OrganizationConfig, UserProfile } from './types';
import type { PhotoMetrics } from './avatar-types';
import { convertJpegToPng, processAvatarInput, validatePngImage, type AvatarStage } from './avatar-pixels';

const MAX_SOURCE_IMAGE_BYTES = 512_000;
const MAX_EMBEDDED_IMAGE_CHARS = 256_000;
export type PhotoIssue = 'not-found' | 'graph-request-failed' | 'unsupported-format' | 'too-large' | 'image-decode-failed' | 'image-processing-failed' | 'image-encoding-failed' | 'signature-size-exceeded';
export type LogoIssue = 'logo-url-invalid' | 'logo-fetch-failed' | 'logo-http-error' | 'logo-headers-unavailable' | 'logo-content-type-invalid' | 'logo-arraybuffer-unavailable' | 'logo-body-read-failed' | 'logo-size-exceeded' | 'logo-png-invalid' | 'logo-image-invalid' | 'logo-encoding-failed' | 'logo-processing-unavailable';
export type LogoStage = 'Logo URL resolution' | 'Logo fetch' | 'Logo HTTP response validation' | 'Logo response body read' | 'Logo PNG validation' | 'Logo image conversion' | 'Logo Base64 encoding' | 'Logo loaded and encoded';
export interface LogoResponseDiagnostic { statusValue: string; statusType: string; okValue: string; okType: string; responseType: string }
export interface LogoUrlDiagnostic { configuredPath: string; validatedPath: string; resolvedUrl: string; responseUrl: string; redirected: string }
export interface PreparedSignatureAssets {
  profile: UserProfile;
  config: OrganizationConfig;
  photoIssue?: PhotoIssue;
  logoIssue?: LogoIssue;
  logoResponseDiagnostic?: LogoResponseDiagnostic;
  logoUrlDiagnostic?: LogoUrlDiagnostic;
  photoMetrics?: PhotoMetrics;
  signatureHtmlChars: number;
  signatureHtml: string;
}
export interface AvatarFit { profile: UserProfile; html: string; included: boolean; issue?: 'signature-size-exceeded' }
interface ImageBytes { bytes: Uint8Array; mimeType: string }
class LogoPreparationError extends Error {
  constructor(readonly category: LogoIssue, readonly stage: LogoStage, message: string, readonly responseDiagnostic?: LogoResponseDiagnostic, readonly urlDiagnostic?: LogoUrlDiagnostic) { super(message); }
}
function displayDiagnosticValue(value: unknown): string {
  if (value === undefined) return 'unavailable';
  if (value === null) return 'null';
  if (typeof value === 'string') return value.slice(0, 32);
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  return `[${typeof value}]`;
}
function logoResponseDiagnostic(response: Response): LogoResponseDiagnostic {
  let status: unknown;
  let ok: unknown;
  let responseType: unknown;
  try { status = response.status; } catch { status = undefined; }
  try { ok = response.ok; } catch { ok = undefined; }
  try { responseType = response.type; } catch { responseType = undefined; }
  return {
    statusValue: displayDiagnosticValue(status), statusType: typeof status,
    okValue: displayDiagnosticValue(ok), okType: typeof ok,
    responseType: typeof responseType === 'string' ? responseType.slice(0, 32) : 'unavailable'
  };
}
function safeDiagnosticUrl(value: string | undefined, base?: string): string {
  if (!value) return 'unavailable';
  if (value.startsWith('data:image/')) return 'embedded image data';
  const absolute = /^https?:\/\/([^/?#]+)([^?#]*)/i.exec(value);
  if (absolute) {
    if (absolute[1].includes('@')) return 'unavailable';
    return `${value.slice(0, value.indexOf('//') + 2)}${absolute[1]}${absolute[2]}`;
  }
  if (value.startsWith('/') && !value.startsWith('//')) return value.split(/[?#]/, 1)[0];
  if (base) return value.split(/[?#]/, 1)[0];
  return 'unavailable';
}
function safeConfiguredLogoPath(value: string | undefined): string {
  if (!value) return 'unavailable';
  if (value.startsWith('data:image/')) return 'embedded image data';
  if (/^https?:\/\//i.test(value)) return safeDiagnosticUrl(value);
  if (value.startsWith('//')) return 'unavailable';
  return value.split(/[?#]/, 1)[0] || 'unavailable';
}

export function resolveImageUrl(source: string, pageUrl: string): string {
  if (source.startsWith('data:image/')) return source;
  const page = new URL(pageUrl);
  // Root-relative assets are rooted at the origin. Avoid runtime URL path normalization here.
  let resolved: string;
  if (source.startsWith('/') && !source.startsWith('//')) {
    if (/[\\\u0000-\u001f]/.test(source) || /%(?:2f|5c)/i.test(source)) throw new Error('Signature images must be hosted on the add-in origin.');
    resolved = `${page.origin}${source}`;
  } else {
    resolved = new URL(source, page).href;
  }
  let url: URL;
  try { url = new URL(resolved); }
  catch { throw new Error('Signature images must be hosted on the add-in origin.'); }
  if (url.origin !== page.origin || url.protocol !== page.protocol || !/^https?:$/.test(url.protocol) || url.username || url.password) {
    throw new Error('Signature images must be hosted on the add-in origin.');
  }
  return resolved;
}

class ImagePreparationError extends Error {
  constructor(readonly category: PhotoIssue, message: string) { super(message); }
}

function canConvertWebpOrGifLogoInBrowser(): boolean {
  try {
    if (typeof Image === 'undefined' || typeof document === 'undefined' || typeof document.createElement !== 'function') return false;
    const canvas = document.createElement('canvas');
    return typeof canvas.getContext === 'function' && canvas.getContext('2d') !== null;
  } catch { return false; }
}
function avatarProcessingFailure(error: unknown): { category: PhotoIssue; stage: AvatarStage } | undefined {
  if (!error || typeof error !== 'object') return undefined;
  const candidate = error as { category?: unknown; stage?: unknown };
  const categories: PhotoIssue[] = ['not-found', 'graph-request-failed', 'unsupported-format', 'too-large', 'image-decode-failed', 'image-processing-failed', 'image-encoding-failed', 'signature-size-exceeded'];
  const stages: AvatarStage[] = ['Photo format validated', 'Photo decoded', 'Avatar resized and masked', 'PNG encoded', 'Avatar size validated', 'Avatar Base64 encoded'];
  return categories.includes(candidate.category as PhotoIssue) && stages.includes(candidate.stage as AvatarStage)
    ? { category: candidate.category as PhotoIssue, stage: candidate.stage as AvatarStage }
    : undefined;
}
function parseDataUri(source: string): ImageBytes {
  const match = /^data:(image\/(?:png|jpeg|jpg|webp|gif));base64,([A-Za-z0-9+/]+={0,2})$/.exec(source);
  if (!match) throw new ImagePreparationError('unsupported-format', 'Embedded image data is invalid.');
  if (match[2].length > Math.ceil(MAX_SOURCE_IMAGE_BYTES * 4 / 3) + 4) throw new ImagePreparationError('too-large', 'Source image is too large.');
  try {
    const bytes = decodeBase64(match[2]);
    if (bytes.length > MAX_SOURCE_IMAGE_BYTES) throw new ImagePreparationError('too-large', 'Source image is too large.');
    return { bytes, mimeType: match[1] };
  } catch (error) {
    if (error instanceof ImagePreparationError) throw error;
    throw new ImagePreparationError('unsupported-format', 'Embedded image data is invalid.');
  }
}
async function sourceImage(source: string, assetBaseUrl?: string, onLogoStep?: (stage: LogoStage, succeeded: boolean) => void, onLogoUrl?: (diagnostic: LogoUrlDiagnostic) => void): Promise<ImageBytes> {
  if (source.startsWith('data:image/')) {
    onLogoUrl?.({ configuredPath: 'embedded image data', validatedPath: 'embedded image data', resolvedUrl: 'embedded image data', responseUrl: 'unavailable', redirected: 'unavailable' });
    onLogoStep?.('Logo URL resolution', false);
    let parsed: ImageBytes;
    try { parsed = parseDataUri(source); }
    catch { throw new LogoPreparationError('logo-url-invalid', 'Logo URL resolution', 'Logo data URI is invalid.'); }
    onLogoStep?.('Logo URL resolution', true);
    return parsed;
  }
  let urlDiagnostic: LogoUrlDiagnostic = {
    configuredPath: safeConfiguredLogoPath(source), validatedPath: safeConfiguredLogoPath(source),
    resolvedUrl: 'unavailable', responseUrl: 'unavailable', redirected: 'unavailable'
  };
  onLogoUrl?.(urlDiagnostic);
  onLogoStep?.('Logo URL resolution', false);
  let baseUrl = assetBaseUrl;
  if (!baseUrl && typeof window !== 'undefined' && window.location?.href) baseUrl = window.location.href;
  if (!baseUrl) throw onLogoStep
    ? new LogoPreparationError('logo-url-invalid', 'Logo URL resolution', 'An explicit same-origin image base URL is required.', undefined, urlDiagnostic)
    : new ImagePreparationError('unsupported-format', 'An explicit same-origin image base URL is required.');
  let url: string;
  try { url = resolveImageUrl(source, baseUrl); }
  catch { throw onLogoStep
    ? new LogoPreparationError('logo-url-invalid', 'Logo URL resolution', 'Image source is not allowed.', undefined, urlDiagnostic)
    : new ImagePreparationError('unsupported-format', 'Image source is not allowed.'); }
  urlDiagnostic = {
    configuredPath: safeConfiguredLogoPath(source), validatedPath: safeConfiguredLogoPath(source),
    resolvedUrl: safeDiagnosticUrl(url), responseUrl: 'unavailable', redirected: 'unavailable'
  };
  onLogoUrl?.(urlDiagnostic);
  onLogoStep?.('Logo URL resolution', true);
  onLogoStep?.('Logo fetch', false);
  let response: Response;
  try { response = await fetch(url, { credentials: 'same-origin' }); }
  catch { throw onLogoStep
    ? new LogoPreparationError('logo-fetch-failed', 'Logo fetch', 'Image request failed.', undefined, urlDiagnostic)
    : new ImagePreparationError('graph-request-failed', 'Image request failed.'); }
  urlDiagnostic = {
    ...urlDiagnostic,
    responseUrl: safeDiagnosticUrl(typeof response?.url === 'string' ? response.url : undefined, url),
    redirected: typeof response?.redirected === 'boolean' ? String(response.redirected) : 'unavailable'
  };
  onLogoUrl?.(urlDiagnostic);
  onLogoStep?.('Logo fetch', true);
  onLogoStep?.('Logo HTTP response validation', false);
  if (!response || typeof response !== 'object') throw new LogoPreparationError('logo-http-error', 'Logo HTTP response validation', 'Logo response is unavailable.', undefined, urlDiagnostic);
  const responseDiagnostic = logoResponseDiagnostic(response);
  if (!response.ok) throw onLogoStep
    ? new LogoPreparationError('logo-http-error', 'Logo HTTP response validation', 'Logo request returned an unsuccessful status.', responseDiagnostic, urlDiagnostic)
    : new ImagePreparationError('graph-request-failed', 'Image request failed.');
  if (!response.headers || typeof response.headers.get !== 'function') throw onLogoStep
    ? new LogoPreparationError('logo-headers-unavailable', 'Logo HTTP response validation', 'Logo response headers are unavailable.', responseDiagnostic, urlDiagnostic)
    : new ImagePreparationError('unsupported-format', 'Image response headers are unavailable.');
  const mimeType = (response.headers.get('content-type') ?? '').split(';', 1)[0].trim().toLowerCase();
  if (!['image/png', 'image/jpeg', 'image/jpg', 'image/webp', 'image/gif'].includes(mimeType)) throw onLogoStep
    ? new LogoPreparationError('logo-content-type-invalid', 'Logo HTTP response validation', 'Image format is not supported.', responseDiagnostic, urlDiagnostic)
    : new ImagePreparationError('unsupported-format', 'Image format is not supported.');
  const declaredBytes = Number(response.headers.get('content-length'));
  if (Number.isFinite(declaredBytes) && declaredBytes > MAX_SOURCE_IMAGE_BYTES) {
    throw onLogoStep
      ? new LogoPreparationError('logo-size-exceeded', 'Logo HTTP response validation', 'Source image is too large.', responseDiagnostic, urlDiagnostic)
      : new ImagePreparationError('too-large', 'Source image is too large.');
  }
  onLogoStep?.('Logo HTTP response validation', true);
  onLogoStep?.('Logo response body read', false);
  if (typeof response.arrayBuffer !== 'function') throw onLogoStep
    ? new LogoPreparationError('logo-arraybuffer-unavailable', 'Logo response body read', 'ArrayBuffer response reading is unavailable.', responseDiagnostic, urlDiagnostic)
    : new ImagePreparationError('graph-request-failed', 'Image data could not be read.');
  let buffer: ArrayBuffer;
  try { buffer = await response.arrayBuffer(); }
  catch { throw onLogoStep
    ? new LogoPreparationError('logo-body-read-failed', 'Logo response body read', 'Image data could not be read.', responseDiagnostic, urlDiagnostic)
    : new ImagePreparationError('graph-request-failed', 'Image data could not be read.'); }
  if (!(buffer instanceof ArrayBuffer)) throw onLogoStep
    ? new LogoPreparationError('logo-body-read-failed', 'Logo response body read', 'Image response data is invalid.', responseDiagnostic, urlDiagnostic)
    : new ImagePreparationError('graph-request-failed', 'Image data could not be read.');
  if (buffer.byteLength > MAX_SOURCE_IMAGE_BYTES) throw onLogoStep
    ? new LogoPreparationError('logo-size-exceeded', 'Logo response body read', 'Source image is too large.', responseDiagnostic, urlDiagnostic)
    : new ImagePreparationError('too-large', 'Source image is too large.');
  onLogoStep?.('Logo response body read', true);
  return { bytes: new Uint8Array(buffer), mimeType };
}
function imageDataUri(image: ImageBytes): string {
  return `data:${image.mimeType};base64,${encodeBase64(image.bytes)}`;
}
function decodeImage(dataUrl: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => resolve(image);
    image.onerror = () => reject(new ImagePreparationError('image-decode-failed', 'Image could not be decoded.'));
    image.src = dataUrl;
  });
}
function canvasDataUrl(canvas: HTMLCanvasElement): string {
  try { return canvas.toDataURL('image/png'); }
  catch { throw new ImagePreparationError('image-processing-failed', 'PNG encoding failed.'); }
}
export function fitAvatarWithinSignatureBudget(profile: UserProfile, config: OrganizationConfig, avatarDataUrl: string): AvatarFit {
  const withoutPhoto = { ...profile, photoDataUrl: undefined, photoBytes: undefined, photoMimeType: undefined };
  const baseHtml = renderSignature(withoutPhoto, config);
  try {
    const withPhoto = { ...profile, photoDataUrl: avatarDataUrl, photoBytes: undefined, photoMimeType: undefined };
    return { profile: withPhoto, html: renderSignature(withPhoto, config), included: true };
  } catch (error) {
    if (error instanceof Error && /30,000 characters|embedded PNG/.test(error.message)) {
      return { profile: withoutPhoto, html: baseHtml, included: false, issue: 'signature-size-exceeded' };
    }
    throw error;
  }
}
async function embeddedLogoPng(source: string | undefined, assetBaseUrl?: string, onLogoStep?: (stage: LogoStage, succeeded: boolean) => void, onLogoUrl?: (diagnostic: LogoUrlDiagnostic) => void): Promise<string> {
  if (!source) throw new LogoPreparationError('logo-url-invalid', 'Logo URL resolution', 'No usable logo URL is configured.');
  const imageBytes = await sourceImage(source, assetBaseUrl, onLogoStep, onLogoUrl);
  if (imageBytes.mimeType === 'image/png') {
    onLogoStep?.('Logo PNG validation', false);
    let dimensions: { width: number; height: number };
    try { dimensions = validatePngImage(imageBytes.bytes); }
    catch (error) {
      if (error instanceof Error && error.message.includes('dimensions exceed')) throw new LogoPreparationError('logo-size-exceeded', 'Logo PNG validation', 'Logo dimensions exceed the image limit.');
      throw new LogoPreparationError('logo-png-invalid', 'Logo PNG validation', 'Logo PNG data is invalid.');
    }
    if (!dimensions.width || !dimensions.height) throw new LogoPreparationError('logo-size-exceeded', 'Logo PNG validation', 'Logo dimensions exceed the image limit.');
    onLogoStep?.('Logo PNG validation', true);
    onLogoStep?.('Logo Base64 encoding', false);
    let dataUrl: string;
    try { dataUrl = imageDataUri(imageBytes); }
    catch { throw new LogoPreparationError('logo-encoding-failed', 'Logo Base64 encoding', 'Logo encoding failed.'); }
    if (dataUrl.length > MAX_EMBEDDED_IMAGE_CHARS) throw new LogoPreparationError('logo-size-exceeded', 'Logo Base64 encoding', 'Logo PNG exceeds the embedded image limit.');
    onLogoStep?.('Logo Base64 encoding', true);
    onLogoStep?.('Logo loaded and encoded', true);
    return dataUrl;
  }
  onLogoStep?.('Logo image conversion', false);
  if (imageBytes.mimeType === 'image/jpeg' || imageBytes.mimeType === 'image/jpg') {
    let converted: Uint8Array;
    try { converted = convertJpegToPng(imageBytes.bytes).bytes; }
    catch (error) {
      const candidate = error && typeof error === 'object' ? error as { category?: unknown } : {};
      if (candidate.category === 'too-large') throw new LogoPreparationError('logo-size-exceeded', 'Logo image conversion', 'Logo dimensions exceed the image limit.');
      if (candidate.category === 'image-encoding-failed') throw new LogoPreparationError('logo-encoding-failed', 'Logo image conversion', 'Logo conversion failed.');
      throw new LogoPreparationError('logo-image-invalid', 'Logo image conversion', 'Logo image data is invalid.');
    }
    const dataUrl = imageDataUri({ bytes: converted, mimeType: 'image/png' });
    if (dataUrl.length > MAX_EMBEDDED_IMAGE_CHARS) throw new LogoPreparationError('logo-size-exceeded', 'Logo image conversion', 'Converted logo exceeds the embedded image limit.');
    onLogoStep?.('Logo image conversion', true);
    onLogoStep?.('Logo loaded and encoded', true);
    return dataUrl;
  }
  if (!canConvertWebpOrGifLogoInBrowser()) throw new LogoPreparationError('logo-processing-unavailable', 'Logo image conversion', 'WebP and GIF logos require browser image processing.');
  try {
    const image = await decodeImage(imageDataUri(imageBytes));
    if (!image.naturalWidth || !image.naturalHeight || image.naturalWidth > 4096 || image.naturalHeight > 4096) {
      throw new LogoPreparationError('logo-size-exceeded', 'Logo image conversion', 'Logo dimensions exceed the image limit.');
    }
    const canvas = document.createElement('canvas'); canvas.width = image.naturalWidth; canvas.height = image.naturalHeight;
    const context = canvas.getContext('2d');
    if (!context) throw new LogoPreparationError('logo-processing-unavailable', 'Logo image conversion', 'Logo canvas is unavailable.');
    context.drawImage(image, 0, 0);
    const dataUrl = canvasDataUrl(canvas);
    if (dataUrl.length > MAX_EMBEDDED_IMAGE_CHARS) throw new LogoPreparationError('logo-size-exceeded', 'Logo image conversion', 'Logo PNG exceeds the embedded image limit.');
    onLogoStep?.('Logo image conversion', true);
    onLogoStep?.('Logo loaded and encoded', true);
    return dataUrl;
  } catch (error) {
    if (error instanceof LogoPreparationError) throw error;
    throw new LogoPreparationError('logo-processing-unavailable', 'Logo image conversion', 'Logo conversion failed.');
  }
}
export interface SignatureAssetOptions {
  assetBaseUrl?: string;
  includePhoto?: boolean;
  configuredLogoPath?: string;
  onLogoStep?: (stage: LogoStage, succeeded: boolean) => void;
  onAvatarStep?: (stage: AvatarStage, succeeded: boolean) => void;
}
export async function prepareSignatureAssets(profile: UserProfile, config: OrganizationConfig, options: SignatureAssetOptions = {}): Promise<PreparedSignatureAssets> {
  let logo = '';
  let logoIssue: LogoIssue | undefined;
  let logoResponseDiagnostic: LogoResponseDiagnostic | undefined;
  let logoUrlDiagnostic: LogoUrlDiagnostic | undefined;
  const reportLogoStep = options.onLogoStep ?? (() => undefined);
  try { logo = await embeddedLogoPng(config.logo, options.assetBaseUrl, reportLogoStep, (diagnostic) => { logoUrlDiagnostic = diagnostic; }); }
  catch (error) {
    if (error instanceof LogoPreparationError) {
      logoIssue = error.category;
      logoResponseDiagnostic = error.responseDiagnostic;
      logoUrlDiagnostic = error.urlDiagnostic ?? logoUrlDiagnostic ?? {
        configuredPath: safeConfiguredLogoPath(options.configuredLogoPath ?? config.logo),
        validatedPath: safeConfiguredLogoPath(config.logo),
        resolvedUrl: 'unavailable', responseUrl: 'unavailable', redirected: 'unavailable'
      };
      options.onLogoStep?.(error.stage, false);
    } else {
      logoIssue = 'logo-encoding-failed';
      options.onLogoStep?.('Logo Base64 encoding', false);
    }
  }
  logoUrlDiagnostic = {
    configuredPath: safeConfiguredLogoPath(options.configuredLogoPath ?? config.logo),
    validatedPath: safeConfiguredLogoPath(config.logo),
    resolvedUrl: logoUrlDiagnostic?.resolvedUrl ?? 'unavailable',
    responseUrl: logoUrlDiagnostic?.responseUrl ?? 'unavailable',
    redirected: logoUrlDiagnostic?.redirected ?? 'unavailable'
  };
  const embeddedConfig = { ...config, logo };
  const withoutPhoto = { ...profile, photoDataUrl: undefined, photoBytes: undefined, photoMimeType: undefined };
  let signatureHtml = renderSignature(withoutPhoto, embeddedConfig);
  let preparedProfile: UserProfile = withoutPhoto;
  let photoIssue: PhotoIssue | undefined;
  let photoMetrics: PhotoMetrics | undefined;
  const hasPhoto = Boolean(profile.photoDataUrl || (profile.photoBytes && profile.photoMimeType));
  if (options.includePhoto !== false && hasPhoto) {
    try {
      let avatarSource: string | { bytes: Uint8Array; mimeType: string };
      if (profile.photoBytes && profile.photoMimeType) avatarSource = { bytes: profile.photoBytes, mimeType: profile.photoMimeType };
      else if (profile.photoDataUrl!.startsWith('data:image/')) avatarSource = profile.photoDataUrl!;
      else avatarSource = await sourceImage(profile.photoDataUrl!, options.assetBaseUrl);
      const avatar = processAvatarInput(avatarSource, options.onAvatarStep);
      const fit = fitAvatarWithinSignatureBudget(profile, embeddedConfig, avatar.dataUrl);
      signatureHtml = fit.html; preparedProfile = fit.profile; photoIssue = fit.issue;
      if (fit.included) photoMetrics = avatar.metrics;
    } catch (error) {
      const avatarError = avatarProcessingFailure(error);
      if (avatarError) {
        photoIssue = avatarError.category;
      } else {
        photoIssue = error instanceof ImagePreparationError ? error.category : 'image-processing-failed';
      }
    }
  }
  if (signatureHtml.length > 30_000) throw new ImagePreparationError('signature-size-exceeded', 'Signature size limit exceeded.');
  return { profile: preparedProfile, config: embeddedConfig, photoIssue, logoIssue, logoResponseDiagnostic, logoUrlDiagnostic, photoMetrics, signatureHtmlChars: signatureHtml.length, signatureHtml };
}
