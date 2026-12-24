import { renderSignature } from './engine';
import type { OrganizationConfig, UserProfile } from './types';

const MAX_SOURCE_IMAGE_BYTES = 512_000;
const MAX_EMBEDDED_IMAGE_CHARS = 256_000;
export const AVATAR_SIZE = 64;
const AVATAR_SUPERSAMPLE = 4;
const AVATAR_TARGET_BYTES = 8 * 1024;
export type PhotoIssue = 'not-found' | 'graph-request-failed' | 'unsupported-format' | 'too-large' | 'image-decode-failed' | 'image-processing-failed' | 'signature-size-exceeded';
export interface PhotoMetrics { sourceBytes: number; pngBytes: number; base64Chars: number }
export interface PreparedSignatureAssets {
  profile: UserProfile;
  config: OrganizationConfig;
  photoIssue?: PhotoIssue;
  photoMetrics?: PhotoMetrics;
  signatureHtmlChars: number;
}
export interface CropRect { sx: number; sy: number; sw: number; sh: number }
export interface AvatarFit { profile: UserProfile; html: string; included: boolean; issue?: 'signature-size-exceeded' }

export function centerCrop(width: number, height: number): CropRect {
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) throw new Error('Image dimensions are invalid.');
  if (width > height) return { sx: (width - height) / 2, sy: 0, sw: height, sh: height };
  if (height > width) return { sx: 0, sy: (height - width) / 2, sw: width, sh: width };
  return { sx: 0, sy: 0, sw: width, sh: height };
}

export function resolveImageUrl(source: string, pageUrl: string): string {
  if (source.startsWith('data:image/')) return source;
  const page = new URL(pageUrl);
  const url = new URL(source, page);
  if (url.origin !== page.origin || url.protocol !== page.protocol || !/^https?:$/.test(url.protocol)) {
    throw new Error('Signature images must be hosted on the add-in origin.');
  }
  return url.href;
}

class ImagePreparationError extends Error {
  constructor(readonly category: PhotoIssue, message: string) { super(message); }
}
export function dataUriToBlob(source: string): Blob {
  const match = /^data:(image\/(?:png|jpeg|jpg|webp|gif));base64,([A-Za-z0-9+/]+={0,2})$/.exec(source);
  if (!match) throw new ImagePreparationError('unsupported-format', 'Embedded image data is invalid.');
  if (match[2].length > Math.ceil(MAX_SOURCE_IMAGE_BYTES * 4 / 3) + 4) {
    throw new ImagePreparationError('too-large', 'Source image is too large.');
  }
  try {
    const binary = atob(match[2]);
    if (binary.length > MAX_SOURCE_IMAGE_BYTES) throw new ImagePreparationError('too-large', 'Source image is too large.');
    const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0));
    return new Blob([bytes], { type: match[1] });
  } catch (error) {
    if (error instanceof ImagePreparationError) throw error;
    throw new ImagePreparationError('unsupported-format', 'Embedded image data is invalid.');
  }
}
async function sourceBlob(source: string): Promise<Blob> {
  if (source.startsWith('data:image/')) return dataUriToBlob(source);
  let url: string;
  try { url = resolveImageUrl(source, window.location.href); }
  catch { throw new ImagePreparationError('unsupported-format', 'Image source is not allowed.'); }
  let response: Response;
  try { response = await fetch(url, { credentials: 'same-origin' }); }
  catch { throw new ImagePreparationError('graph-request-failed', 'Image request failed.'); }
  if (!response.ok) throw new ImagePreparationError('graph-request-failed', 'Image request failed.');
  let blob: Blob;
  try { blob = await response.blob(); }
  catch { throw new ImagePreparationError('graph-request-failed', 'Image data could not be read.'); }
  const type = blob.type.toLowerCase();
  if (!['image/png', 'image/jpeg', 'image/jpg', 'image/webp', 'image/gif'].includes(type)) {
    throw new ImagePreparationError('unsupported-format', 'Image format is not supported.');
  }
  if (blob.size > MAX_SOURCE_IMAGE_BYTES) throw new ImagePreparationError('too-large', 'Source image is too large.');
  return blob;
}
function blobDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(new ImagePreparationError('graph-request-failed', 'Image data could not be read.'));
    reader.readAsDataURL(blob);
  });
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
  const withoutPhoto = { ...profile, photoDataUrl: undefined };
  const baseHtml = renderSignature(withoutPhoto, config);
  try {
    return { profile: { ...profile, photoDataUrl: avatarDataUrl }, html: renderSignature({ ...profile, photoDataUrl: avatarDataUrl }, config), included: true };
  } catch (error) {
    if (error instanceof Error && /30,000 characters|embedded PNG/.test(error.message)) {
      return { profile: withoutPhoto, html: baseHtml, included: false, issue: 'signature-size-exceeded' };
    }
    throw error;
  }
}
async function embeddedLogoPng(source: string): Promise<string> {
  const blob = await sourceBlob(source);
  if (blob.type.toLowerCase() === 'image/png') {
    const dataUrl = await blobDataUrl(blob);
    if (dataUrl.length > MAX_EMBEDDED_IMAGE_CHARS) throw new ImagePreparationError('too-large', 'Logo PNG exceeds the embedded image limit.');
    return dataUrl;
  }
  const image = await decodeImage(await blobDataUrl(blob));
  if (!image.naturalWidth || !image.naturalHeight || image.naturalWidth > 4096 || image.naturalHeight > 4096) {
    throw new ImagePreparationError('too-large', 'Logo dimensions exceed the image limit.');
  }
  const canvas = document.createElement('canvas'); canvas.width = image.naturalWidth; canvas.height = image.naturalHeight;
  const context = canvas.getContext('2d');
  if (!context) throw new ImagePreparationError('image-processing-failed', 'Logo canvas is unavailable.');
  context.drawImage(image, 0, 0);
  const dataUrl = canvasDataUrl(canvas);
  if (dataUrl.length > MAX_EMBEDDED_IMAGE_CHARS) throw new ImagePreparationError('too-large', 'Logo PNG exceeds the embedded image limit.');
  return dataUrl;
}

async function circularPng(source: string): Promise<{ dataUrl: string; metrics: PhotoMetrics }> {
  const blob = await sourceBlob(source);
  const sourceDataUrl = await blobDataUrl(blob);
  const image = await decodeImage(sourceDataUrl);
  if (!image.naturalWidth || !image.naturalHeight) throw new ImagePreparationError('image-decode-failed', 'Image dimensions are unavailable.');
  const finalCanvas = drawCircularAvatar(image, image.naturalWidth, image.naturalHeight);
  let dataUrl = canvasDataUrl(finalCanvas);
  if (dataUrlMetrics(dataUrl, blob.size).pngBytes > AVATAR_TARGET_BYTES) {
    quantize(finalCanvas, 5); dataUrl = canvasDataUrl(finalCanvas);
  }
  if (dataUrlMetrics(dataUrl, blob.size).pngBytes > AVATAR_TARGET_BYTES) {
    quantize(finalCanvas, 4); dataUrl = canvasDataUrl(finalCanvas);
  }
  if (dataUrl.length > MAX_EMBEDDED_IMAGE_CHARS) throw new ImagePreparationError('too-large', 'Avatar PNG exceeds the embedded image limit.');
  return { dataUrl, metrics: dataUrlMetrics(dataUrl, blob.size) };
}

export async function prepareSignatureAssets(profile: UserProfile, config: OrganizationConfig): Promise<PreparedSignatureAssets> {
  const logo = await embeddedLogoPng(config.logo);
  const embeddedConfig = { ...config, logo };
  const withoutPhoto = { ...profile, photoDataUrl: undefined };
  let signatureHtml = renderSignature(withoutPhoto, embeddedConfig);
  let preparedProfile: UserProfile = withoutPhoto;
  let photoIssue: PhotoIssue | undefined;
  let photoMetrics: PhotoMetrics | undefined;
  if (profile.photoDataUrl) {
    try {
      const avatar = await circularPng(profile.photoDataUrl);
      const fit = fitAvatarWithinSignatureBudget(profile, embeddedConfig, avatar.dataUrl);
      signatureHtml = fit.html; preparedProfile = fit.profile; photoIssue = fit.issue;
      if (fit.included) photoMetrics = avatar.metrics;
    } catch (error) {
      photoIssue = error instanceof ImagePreparationError ? error.category : 'image-processing-failed';
    }
  }
  if (signatureHtml.length > 30_000) throw new ImagePreparationError('signature-size-exceeded', 'Signature size limit exceeded.');
  return { profile: preparedProfile, config: embeddedConfig, photoIssue, photoMetrics, signatureHtmlChars: signatureHtml.length };
}
