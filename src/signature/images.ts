import { renderSignature } from './engine';
import { decodeBase64, encodeBase64 } from './base64';
import type { OrganizationConfig, UserProfile } from './types';
import { AVATAR_SIZE, type PhotoMetrics } from './avatar-types';
import type { AvatarInput, AvatarStage } from './avatar-pixels';

const MAX_SOURCE_IMAGE_BYTES = 512_000;
const MAX_EMBEDDED_IMAGE_CHARS = 256_000;
export { AVATAR_SIZE };
const AVATAR_SUPERSAMPLE = 4;
const AVATAR_TARGET_BYTES = 8 * 1024;
export type PhotoIssue = 'not-found' | 'graph-request-failed' | 'unsupported-format' | 'too-large' | 'image-decode-failed' | 'image-processing-failed' | 'image-encoding-failed' | 'signature-size-exceeded';
export type LogoIssue = 'logo-url-invalid' | 'logo-fetch-failed' | 'logo-http-error' | 'logo-headers-unavailable' | 'logo-content-type-invalid' | 'logo-arraybuffer-unavailable' | 'logo-body-read-failed' | 'logo-size-exceeded' | 'logo-png-invalid' | 'logo-encoding-failed' | 'logo-processing-unavailable';
export type LogoStage = 'Logo URL resolution' | 'Logo fetch' | 'Logo HTTP response validation' | 'Logo response body read' | 'Logo PNG validation' | 'Logo browser image conversion' | 'Logo Base64 encoding' | 'Logo loaded and encoded';
export interface LogoResponseDiagnostic { statusValue: string; statusType: string; okValue: string; okType: string; responseType: string }
export interface LogoUrlDiagnostic { configuredPath: string; validatedPath: string; resolvedUrl: string; responseUrl: string; redirected: string }
export type { PhotoMetrics } from './avatar-types';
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
export interface CropRect { sx: number; sy: number; sw: number; sh: number }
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

export function centerCrop(width: number, height: number): CropRect {
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) throw new Error('Image dimensions are invalid.');
  if (width > height) return { sx: (width - height) / 2, sy: 0, sw: height, sh: height };
  if (height > width) return { sx: 0, sy: (height - width) / 2, sw: width, sh: width };
  return { sx: 0, sy: 0, sw: width, sh: height };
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

export function hasCanvasImageProcessing(): boolean {
  try {
    if (typeof Image === 'undefined' || typeof document === 'undefined' || typeof document.createElement !== 'function') return false;
    const canvas = document.createElement('canvas');
    return typeof canvas.getContext === 'function' && canvas.getContext('2d') !== null;
  } catch { return false; }
}

class ImagePreparationError extends Error {
  constructor(readonly category: PhotoIssue, message: string) { super(message); }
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
export function dataUriToBlob(source: string): Blob {
  const match = /^data:(image\/(?:png|jpeg|jpg|webp|gif));base64,([A-Za-z0-9+/]+={0,2})$/.exec(source);
  if (!match) throw new ImagePreparationError('unsupported-format', 'Embedded image data is invalid.');
  if (match[2].length > Math.ceil(MAX_SOURCE_IMAGE_BYTES * 4 / 3) + 4) {
    throw new ImagePreparationError('too-large', 'Source image is too large.');
  }
  try {
    const bytes = decodeBase64(match[2]);
    if (bytes.length > MAX_SOURCE_IMAGE_BYTES) throw new ImagePreparationError('too-large', 'Source image is too large.');
    return new Blob([Uint8Array.from(bytes).buffer as ArrayBuffer], { type: match[1] });
  } catch (error) {
    if (error instanceof ImagePreparationError) throw error;
    throw new ImagePreparationError('unsupported-format', 'Embedded image data is invalid.');
  }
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
export function decodeImage(dataUrl: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => resolve(image);
    image.onerror = () => reject(new ImagePreparationError('image-decode-failed', 'Image could not be decoded.'));
    image.src = dataUrl;
  });
}
function dataUrlMetrics(dataUrl: string, sourceBytes: number): PhotoMetrics {
  const base64Chars = dataUrl.slice(dataUrl.indexOf(',') + 1).length;
  const padding = dataUrl.endsWith('==') ? 2 : dataUrl.endsWith('=') ? 1 : 0;
  return { sourceBytes, pngBytes: Math.floor(base64Chars * 3 / 4) - padding, base64Chars };
}
function quantize(canvas: HTMLCanvasElement, bits: 5 | 4): void {
  const context = canvas.getContext('2d');
  if (!context) throw new ImagePreparationError('image-processing-failed', 'Image processing is unavailable.');
  const image = context.getImageData(0, 0, canvas.width, canvas.height);
  const mask = bits === 5 ? 0xf8 : 0xf0;
  for (let i = 0; i < image.data.length; i += 4) {
    if (image.data[i + 3] !== 0) {
      image.data[i] &= mask; image.data[i + 1] &= mask; image.data[i + 2] &= mask;
    }
  }
  context.putImageData(image, 0, 0);
}
function canvasDataUrl(canvas: HTMLCanvasElement): string {
  try { return canvas.toDataURL('image/png'); }
  catch { throw new ImagePreparationError('image-processing-failed', 'PNG encoding failed.'); }
}
export function drawCircularAvatar(
  image: CanvasImageSource,
  width: number,
  height: number,
  createCanvas: () => HTMLCanvasElement = () => document.createElement('canvas')
): HTMLCanvasElement {
  const crop = centerCrop(width, height);
  const highSize = AVATAR_SIZE * AVATAR_SUPERSAMPLE;
  const high = createCanvas(); high.width = highSize; high.height = highSize;
  const highContext = high.getContext('2d');
  if (!highContext) throw new ImagePreparationError('image-processing-failed', 'High-resolution canvas is unavailable.');
  highContext.imageSmoothingEnabled = true; highContext.imageSmoothingQuality = 'high';
  highContext.beginPath(); highContext.arc(highSize / 2, highSize / 2, highSize / 2, 0, Math.PI * 2); highContext.clip();
  highContext.drawImage(image, crop.sx, crop.sy, crop.sw, crop.sh, 0, 0, highSize, highSize);
  const finalCanvas = createCanvas(); finalCanvas.width = AVATAR_SIZE; finalCanvas.height = AVATAR_SIZE;
  const finalContext = finalCanvas.getContext('2d');
  if (!finalContext) throw new ImagePreparationError('image-processing-failed', 'Avatar canvas is unavailable.');
  finalContext.imageSmoothingEnabled = true; finalContext.imageSmoothingQuality = 'high';
  finalContext.drawImage(high, 0, 0, highSize, highSize, 0, 0, AVATAR_SIZE, AVATAR_SIZE);
  return finalCanvas;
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
  onLogoStep?.('Logo PNG validation', false);
  if (imageBytes.mimeType === 'image/png') {
    const signature = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
    if (imageBytes.bytes.length < 24 || signature.some((byte, index) => imageBytes.bytes[index] !== byte)) {
      throw new LogoPreparationError('logo-png-invalid', 'Logo PNG validation', 'Logo PNG data is invalid.');
    }
    const width = ((imageBytes.bytes[16] << 24) | (imageBytes.bytes[17] << 16) | (imageBytes.bytes[18] << 8) | imageBytes.bytes[19]) >>> 0;
    const height = ((imageBytes.bytes[20] << 24) | (imageBytes.bytes[21] << 16) | (imageBytes.bytes[22] << 8) | imageBytes.bytes[23]) >>> 0;
    if (!width || !height || width > 4096 || height > 4096) throw new LogoPreparationError('logo-size-exceeded', 'Logo PNG validation', 'Logo dimensions exceed the image limit.');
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
  onLogoStep?.('Logo browser image conversion', false);
  if (!hasCanvasImageProcessing()) throw new LogoPreparationError('logo-processing-unavailable', 'Logo browser image conversion', 'A non-PNG logo requires browser image processing.');
  try {
    const image = await decodeImage(imageDataUri(imageBytes));
    if (!image.naturalWidth || !image.naturalHeight || image.naturalWidth > 4096 || image.naturalHeight > 4096) {
      throw new LogoPreparationError('logo-size-exceeded', 'Logo browser image conversion', 'Logo dimensions exceed the image limit.');
    }
    const canvas = document.createElement('canvas'); canvas.width = image.naturalWidth; canvas.height = image.naturalHeight;
    const context = canvas.getContext('2d');
    if (!context) throw new LogoPreparationError('logo-processing-unavailable', 'Logo browser image conversion', 'Logo canvas is unavailable.');
    context.drawImage(image, 0, 0);
    const dataUrl = canvasDataUrl(canvas);
    if (dataUrl.length > MAX_EMBEDDED_IMAGE_CHARS) throw new LogoPreparationError('logo-size-exceeded', 'Logo browser image conversion', 'Logo PNG exceeds the embedded image limit.');
    onLogoStep?.('Logo browser image conversion', true);
    onLogoStep?.('Logo loaded and encoded', true);
    return dataUrl;
  } catch (error) {
    if (error instanceof LogoPreparationError) throw error;
    throw new LogoPreparationError('logo-processing-unavailable', 'Logo browser image conversion', 'Logo conversion failed.');
  }
}

async function circularPng(sourceUri: string, assetBaseUrl?: string): Promise<{ dataUrl: string; metrics: PhotoMetrics }> {
  const sourceImageBytes = await sourceImage(sourceUri, assetBaseUrl);
  const sourceDataUrl = imageDataUri(sourceImageBytes);
  const image = await decodeImage(sourceDataUrl);
  if (!image.naturalWidth || !image.naturalHeight) throw new ImagePreparationError('image-decode-failed', 'Image dimensions are unavailable.');
  const finalCanvas = drawCircularAvatar(image, image.naturalWidth, image.naturalHeight);
  let dataUrl = canvasDataUrl(finalCanvas);
  if (dataUrlMetrics(dataUrl, sourceImageBytes.bytes.length).pngBytes > AVATAR_TARGET_BYTES) {
    quantize(finalCanvas, 5); dataUrl = canvasDataUrl(finalCanvas);
  }
  if (dataUrlMetrics(dataUrl, sourceImageBytes.bytes.length).pngBytes > AVATAR_TARGET_BYTES) {
    quantize(finalCanvas, 4); dataUrl = canvasDataUrl(finalCanvas);
  }
  if (dataUrl.length > MAX_EMBEDDED_IMAGE_CHARS) throw new ImagePreparationError('too-large', 'Avatar PNG exceeds the embedded image limit.');
  return { dataUrl, metrics: dataUrlMetrics(dataUrl, sourceImageBytes.bytes.length) };
}

export interface SignatureAssetOptions {
  assetBaseUrl?: string;
  includePhoto?: boolean;
  configuredLogoPath?: string;
  onLogoStep?: (stage: LogoStage, succeeded: boolean) => void;
  avatarProcessor?: (source: string | AvatarInput, onStage?: (stage: AvatarStage, succeeded: boolean) => void) => { dataUrl: string; metrics: PhotoMetrics } | Promise<{ dataUrl: string; metrics: PhotoMetrics }>;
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
      const avatar = options.avatarProcessor
        ? await options.avatarProcessor(profile.photoBytes && profile.photoMimeType ? { bytes: profile.photoBytes, mimeType: profile.photoMimeType } : profile.photoDataUrl!, options.onAvatarStep)
        : await circularPng(profile.photoDataUrl!, options.assetBaseUrl);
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
