import { decodeJpeg } from '@jimp/jpeg-js';
import UPNG from '@upng/upng-js/dist/UPNG.esm.js';
import { decodeBase64, encodeBase64 } from './base64';
import { AVATAR_SIZE, type PhotoMetrics } from './avatar-types';

const MAX_SOURCE_IMAGE_BYTES = 512_000;
const MAX_SOURCE_PIXELS = 1_000_000;
const MAX_LOGO_DIMENSION = 4096;
const MAX_LOGO_PIXELS = MAX_LOGO_DIMENSION * MAX_LOGO_DIMENSION;
const MAX_AVATAR_PNG_BYTES = 8 * 1024;
const SAMPLE_GRID = 4;
const DATA_URI = /^data:(image\/(?:png|jpeg|jpg));base64,([A-Za-z0-9+/]+={0,2})$/i;

export type AvatarStage = 'Photo format validated' | 'Photo decoded' | 'Avatar resized and masked' | 'PNG encoded' | 'Avatar size validated' | 'Avatar Base64 encoded';
export type AvatarFailure = 'unsupported-format' | 'too-large' | 'image-decode-failed' | 'image-processing-failed' | 'image-encoding-failed';
export interface AvatarResult { dataUrl: string; metrics: PhotoMetrics }
export interface AvatarInput { bytes: Uint8Array; mimeType: string }
export class AvatarProcessingError extends Error {
  constructor(readonly category: AvatarFailure, readonly stage: AvatarStage, message: string) { super(message); }
}
interface Pixels { width: number; height: number; data: Uint8Array }
interface PngHeader { width: number; height: number; colorType: number }
type StageReporter = (stage: AvatarStage, succeeded: boolean) => void;

const PNG_CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let value = 0; value < 256; value++) {
    let crc = value;
    for (let bit = 0; bit < 8; bit++) crc = (crc & 1) ? (0xedb88320 ^ (crc >>> 1)) : (crc >>> 1);
    table[value] = crc >>> 0;
  }
  return table;
})();

function fail(category: AvatarFailure, stage: AvatarStage, message: string): never {
  throw new AvatarProcessingError(category, stage, message);
}

function readJpegDimensions(bytes: Uint8Array): { width: number; height: number } {
  if (bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) throw new Error('Invalid JPEG signature.');
  let offset = 2;
  while (offset < bytes.length) {
    while (offset < bytes.length && bytes[offset] !== 0xff) offset++;
    while (offset < bytes.length && bytes[offset] === 0xff) offset++;
    if (offset >= bytes.length) break;
    const marker = bytes[offset++];
    if (marker === 0xd9 || marker === 0xda) break;
    if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue;
    if (offset + 2 > bytes.length) break;
    const length = (bytes[offset] << 8) | bytes[offset + 1];
    if (length < 2 || offset + length > bytes.length) throw new Error('Invalid JPEG segment.');
    const isStartOfFrame = (marker >= 0xc0 && marker <= 0xc3) || (marker >= 0xc5 && marker <= 0xc7) || (marker >= 0xc9 && marker <= 0xcb) || (marker >= 0xcd && marker <= 0xcf);
    if (isStartOfFrame) {
      if (length < 7) throw new Error('Invalid JPEG frame header.');
      return { height: (bytes[offset + 3] << 8) | bytes[offset + 4], width: (bytes[offset + 5] << 8) | bytes[offset + 6] };
    }
    offset += length;
  }
  throw new Error('JPEG dimensions are unavailable.');
}

function validateDimensions(width: number, height: number, stage: AvatarStage): void {
  if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0 || width * height > MAX_SOURCE_PIXELS) {
    fail('too-large', stage, 'Source image dimensions exceed the pixel limit.');
  }
}

function readPngHeader(bytes: Uint8Array): PngHeader {
  if (bytes.length < 33 || bytes[8] !== 0 || bytes[9] !== 0 || bytes[10] !== 0 || bytes[11] !== 13 ||
      bytes[12] !== 0x49 || bytes[13] !== 0x48 || bytes[14] !== 0x44 || bytes[15] !== 0x52) {
    throw new Error('PNG header is invalid.');
  }
  const read32 = (offset: number) => bytes[offset] * 0x1000000 + (bytes[offset + 1] << 16) + (bytes[offset + 2] << 8) + bytes[offset + 3];
  return { width: read32(16), height: read32(20), colorType: bytes[25] };
}

function validatePngChunks(bytes: Uint8Array): void {
  const read32 = (offset: number) => bytes[offset] * 0x1000000 + (bytes[offset + 1] << 16) + (bytes[offset + 2] << 8) + bytes[offset + 3];
  let offset = 8;
  let sawHeader = false;
  let sawEnd = false;
  while (offset + 12 <= bytes.length) {
    const length = read32(offset);
    const dataStart = offset + 8;
    const crcOffset = dataStart + length;
    if (length > bytes.length || crcOffset + 4 > bytes.length) throw new Error('PNG chunk exceeds the source limit.');
    const chunkName = String.fromCharCode(bytes[offset + 4], bytes[offset + 5], bytes[offset + 6], bytes[offset + 7]);
    if (!sawHeader && (chunkName !== 'IHDR' || length !== 13)) throw new Error('PNG header chunk is invalid.');
    if (chunkName === 'IHDR') {
      if (sawHeader || offset !== 8 || length !== 13) throw new Error('PNG header chunk is invalid.');
      sawHeader = true;
    }
    let crc = 0xffffffff;
    for (let index = offset + 4; index < crcOffset; index++) crc = PNG_CRC_TABLE[(crc ^ bytes[index]) & 0xff] ^ (crc >>> 8);
    if (((crc ^ 0xffffffff) >>> 0) !== read32(crcOffset)) throw new Error('PNG chunk checksum is invalid.');
    offset = crcOffset + 4;
    if (chunkName === 'IEND') {
      if (length !== 0) throw new Error('PNG end chunk is invalid.');
      sawEnd = true;
      break;
    }
  }
  if (!sawHeader || !sawEnd) throw new Error('PNG is incomplete.');
}

export function validatePngImage(bytes: Uint8Array, maxDimension = MAX_LOGO_DIMENSION): { width: number; height: number } {
  const signature = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
  if (bytes.length < 33 || signature.some((value, index) => bytes[index] !== value)) throw new Error('PNG signature is invalid.');
  const header = readPngHeader(bytes);
  if (!header.width || !header.height || header.width > maxDimension || header.height > maxDimension) throw new Error('PNG dimensions exceed the image limit.');
  validatePngChunks(bytes);
  return { width: header.width, height: header.height };
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.length);
  copy.set(bytes);
  return copy.buffer;
}

function jpegExifOrientation(exif?: Uint8Array): number {
  if (!exif) return 1;
  let base = 0;
  if (exif.length >= 6 && exif[0] === 0x45 && exif[1] === 0x78 && exif[2] === 0x69 && exif[3] === 0x66) base = 6;
  if (base + 8 > exif.length) return 1;
  const littleEndian = exif[base] === 0x49 && exif[base + 1] === 0x49;
  if (!littleEndian && !(exif[base] === 0x4d && exif[base + 1] === 0x4d)) return 1;
  const read16 = (offset: number) => littleEndian ? exif[offset] | (exif[offset + 1] << 8) : (exif[offset] << 8) | exif[offset + 1];
  const read32 = (offset: number) => littleEndian
    ? (exif[offset] | (exif[offset + 1] << 8) | (exif[offset + 2] << 16) | (exif[offset + 3] << 24)) >>> 0
    : ((exif[offset] << 24) | (exif[offset + 1] << 16) | (exif[offset + 2] << 8) | exif[offset + 3]) >>> 0;
  if (read16(base + 2) !== 42) return 1;
  const ifd = base + read32(base + 4);
  if (ifd + 2 > exif.length) return 1;
  const count = read16(ifd);
  for (let index = 0; index < count; index++) {
    const entry = ifd + 2 + index * 12;
    if (entry + 12 > exif.length) return 1;
    if (read16(entry) !== 0x0112 || read16(entry + 2) !== 3 || read32(entry + 4) < 1) continue;
    const value = read32(entry + 4) === 1 ? read16(entry + 8) : read16(base + read32(entry + 8));
    return value >= 1 && value <= 8 ? value : 1;
  }
  return 1;
}

function orientJpeg(decoded: Pixels, orientation: number): Pixels {
  if (orientation === 1) return decoded;
  const swap = orientation >= 5;
  const width = swap ? decoded.height : decoded.width;
  const height = swap ? decoded.width : decoded.height;
  const output = new Uint8Array(width * height * 4);
  for (let y = 0; y < decoded.height; y++) {
    for (let x = 0; x < decoded.width; x++) {
      let outputX = x; let outputY = y;
      if (orientation === 2) outputX = decoded.width - 1 - x;
      else if (orientation === 3) { outputX = decoded.width - 1 - x; outputY = decoded.height - 1 - y; }
      else if (orientation === 4) outputY = decoded.height - 1 - y;
      else if (orientation === 5) { outputX = y; outputY = x; }
      else if (orientation === 6) { outputX = decoded.height - 1 - y; outputY = x; }
      else if (orientation === 7) { outputX = decoded.height - 1 - y; outputY = decoded.width - 1 - x; }
      else if (orientation === 8) { outputX = y; outputY = decoded.width - 1 - x; }
      const sourceIndex = (y * decoded.width + x) * 4;
      const targetIndex = (outputY * width + outputX) * 4;
      output.set(decoded.data.subarray(sourceIndex, sourceIndex + 4), targetIndex);
    }
  }
  return { width, height, data: output };
}

function decodeSource(bytes: Uint8Array, mimeType: string): Pixels {
  try {
    if (mimeType === 'image/png') {
      const header = readPngHeader(bytes);
      validateDimensions(header.width, header.height, 'Photo format validated');
      validatePngChunks(bytes);
      const decoded = UPNG.decode(toArrayBuffer(bytes));
      const data = new Uint8Array(UPNG.toRGBA8(decoded)[0]);
      if (decoded.width !== header.width || decoded.height !== header.height || data.length !== header.width * header.height * 4) {
        fail('image-decode-failed', 'Photo decoded', 'Decoded PNG dimensions or pixels are invalid.');
      }
      return { width: decoded.width, height: decoded.height, data };
    }
    const dimensions = readJpegDimensions(bytes);
    validateDimensions(dimensions.width, dimensions.height, 'Photo format validated');
    const decoded = decodeJpeg(bytes, {
      formatAsRGBA: true,
      tolerantDecoding: false,
      allowTruncated: false,
      maxResolutionInMP: MAX_SOURCE_PIXELS / 1_000_000,
      maxMemoryUsageInMB: 16
    });
    const pixels = { width: decoded.width, height: decoded.height, data: decoded.data };
    return orientJpeg(pixels, jpegExifOrientation(decoded.exifBuffer));
  } catch (error) {
    if (error instanceof AvatarProcessingError) throw error;
    fail('image-decode-failed', 'Photo decoded', 'Source image could not be decoded.');
  }
}

function sampleBilinear(source: Pixels, x: number, y: number): [number, number, number, number] {
  const clampedX = Math.max(0, Math.min(source.width - 1, x));
  const clampedY = Math.max(0, Math.min(source.height - 1, y));
  const x0 = Math.floor(clampedX); const y0 = Math.floor(clampedY);
  const x1 = Math.min(source.width - 1, x0 + 1); const y1 = Math.min(source.height - 1, y0 + 1);
  const tx = clampedX - x0; const ty = clampedY - y0;
  const topLeft = (y0 * source.width + x0) * 4;
  const topRight = (y0 * source.width + x1) * 4;
  const bottomLeft = (y1 * source.width + x0) * 4;
  const bottomRight = (y1 * source.width + x1) * 4;
  const weights = [(1 - tx) * (1 - ty), tx * (1 - ty), (1 - tx) * ty, tx * ty];
  const indexes = [topLeft, topRight, bottomLeft, bottomRight];
  let alpha = 0; let red = 0; let green = 0; let blue = 0;
  for (let index = 0; index < 4; index++) {
    const sample = indexes[index]; const weightedAlpha = source.data[sample + 3] * weights[index];
    alpha += weightedAlpha;
    red += source.data[sample] * weightedAlpha;
    green += source.data[sample + 1] * weightedAlpha;
    blue += source.data[sample + 2] * weightedAlpha;
  }
  return alpha > 0 ? [red / alpha, green / alpha, blue / alpha, alpha] : [0, 0, 0, 0];
}

function circleCrop(source: Pixels): Uint8Array {
  const side = Math.min(source.width, source.height);
  const left = (source.width - side) / 2;
  const top = (source.height - side) / 2;
  const output = new Uint8Array(AVATAR_SIZE * AVATAR_SIZE * 4);
  const radius = AVATAR_SIZE / 2;
  const radiusSquared = radius * radius;
  const sampleCount = SAMPLE_GRID * SAMPLE_GRID;

  for (let y = 0; y < AVATAR_SIZE; y++) {
    for (let x = 0; x < AVATAR_SIZE; x++) {
      let red = 0; let green = 0; let blue = 0; let alpha = 0;
      for (let sy = 0; sy < SAMPLE_GRID; sy++) {
        for (let sx = 0; sx < SAMPLE_GRID; sx++) {
          const outputX = x + (sx + 0.5) / SAMPLE_GRID;
          const outputY = y + (sy + 0.5) / SAMPLE_GRID;
          const dx = outputX - radius; const dy = outputY - radius;
          if (dx * dx + dy * dy > radiusSquared) continue;
          const sourceX = left + outputX * side / AVATAR_SIZE - 0.5;
          const sourceY = top + outputY * side / AVATAR_SIZE - 0.5;
          const pixel = sampleBilinear(source, sourceX, sourceY);
          red += pixel[0] * pixel[3]; green += pixel[1] * pixel[3]; blue += pixel[2] * pixel[3]; alpha += pixel[3];
        }
      }
      const index = (y * AVATAR_SIZE + x) * 4;
      output[index + 3] = Math.round(alpha / sampleCount);
      if (alpha > 0) {
        output[index] = Math.round(red / alpha);
        output[index + 1] = Math.round(green / alpha);
        output[index + 2] = Math.round(blue / alpha);
      }
    }
  }
  return output;
}

function quantize(data: Uint8Array, bits: 5 | 4): Uint8Array {
  const result = data.slice();
  const mask = bits === 5 ? 0xf8 : 0xf0;
  for (let index = 0; index < result.length; index += 4) {
    if (result[index + 3] !== 0) {
      result[index] &= mask; result[index + 1] &= mask; result[index + 2] &= mask;
    }
  }
  return result;
}

function encodeAvatarPng(data: Uint8Array): Uint8Array {
  const encoded = UPNG.encode([toArrayBuffer(data)], AVATAR_SIZE, AVATAR_SIZE, 0);
  return new Uint8Array(encoded);
}

export function convertJpegToPng(sourceBytes: Uint8Array, maxDimension = MAX_LOGO_DIMENSION): { bytes: Uint8Array; width: number; height: number } {
  if (!(sourceBytes instanceof Uint8Array) || sourceBytes.length < 4 || sourceBytes.length > MAX_SOURCE_IMAGE_BYTES) {
    fail(sourceBytes?.length > MAX_SOURCE_IMAGE_BYTES ? 'too-large' : 'unsupported-format', 'Photo format validated', 'JPEG input is invalid or too large.');
  }
  if (sourceBytes[0] !== 0xff || sourceBytes[1] !== 0xd8) fail('unsupported-format', 'Photo format validated', 'JPEG signature is invalid.');
  const dimensions = readJpegDimensions(sourceBytes);
  if (dimensions.width > maxDimension || dimensions.height > maxDimension || dimensions.width * dimensions.height > MAX_LOGO_PIXELS) {
    fail('too-large', 'Photo format validated', 'JPEG dimensions exceed the image limit.');
  }
  let decoded: Pixels;
  try {
    const result = decodeJpeg(sourceBytes, {
      formatAsRGBA: true,
      tolerantDecoding: false,
      allowTruncated: false,
      maxResolutionInMP: MAX_LOGO_PIXELS / 1_000_000,
      maxMemoryUsageInMB: 96
    });
    if (result.width !== dimensions.width || result.height !== dimensions.height || result.data.length !== result.width * result.height * 4) {
      fail('image-decode-failed', 'Photo decoded', 'JPEG pixels are invalid.');
    }
    decoded = orientJpeg({ width: result.width, height: result.height, data: result.data }, jpegExifOrientation(result.exifBuffer));
  } catch (error) {
    if (error instanceof AvatarProcessingError) throw error;
    fail('image-decode-failed', 'Photo decoded', 'JPEG could not be decoded.');
  }
  if (decoded.width > maxDimension || decoded.height > maxDimension || decoded.data.length !== decoded.width * decoded.height * 4) {
    fail('too-large', 'Photo decoded', 'Oriented JPEG dimensions exceed the image limit.');
  }
  try {
    const bytes = new Uint8Array(UPNG.encode([toArrayBuffer(decoded.data)], decoded.width, decoded.height, 0));
    validatePngImage(bytes, maxDimension);
    return { bytes, width: decoded.width, height: decoded.height };
  } catch {
    fail('image-encoding-failed', 'PNG encoded', 'JPEG conversion to PNG failed.');
  }
}

export function processAvatarBytes(sourceBytes: Uint8Array, sourceMimeType: string, onStage?: StageReporter): AvatarResult {
  let stage: AvatarStage = 'Photo format validated';
  onStage?.(stage, false);
  const mimeType = sourceMimeType.toLowerCase() === 'image/jpg' ? 'image/jpeg' : sourceMimeType.toLowerCase();
  if (mimeType !== 'image/png' && mimeType !== 'image/jpeg') fail('unsupported-format', stage, 'Source image format is not supported.');
  const bytes = sourceBytes;
  if (!(bytes instanceof Uint8Array)) fail('unsupported-format', stage, 'Source image data is invalid.');
  if (bytes.length === 0 || bytes.length > MAX_SOURCE_IMAGE_BYTES) fail('too-large', stage, 'Source image size exceeds the byte limit.');
  // Validate the binary signature before handing bytes to a codec.
  const isPng = bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47 && bytes[4] === 0x0d && bytes[5] === 0x0a && bytes[6] === 0x1a && bytes[7] === 0x0a;
  const isJpeg = bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xd8;
  if ((mimeType === 'image/png' && !isPng) || (mimeType === 'image/jpeg' && !isJpeg)) fail('unsupported-format', stage, 'Source image signature does not match its format.');
  onStage?.(stage, true);

  stage = 'Photo decoded'; onStage?.(stage, false);
  const decoded = decodeSource(bytes, mimeType);
  if (decoded.data.length !== decoded.width * decoded.height * 4) fail('image-decode-failed', stage, 'Decoded pixel data is invalid.');
  onStage?.(stage, true);

  stage = 'Avatar resized and masked'; onStage?.(stage, false);
  let pixels: Uint8Array;
  try { pixels = circleCrop(decoded); }
  catch { fail('image-processing-failed', stage, 'Avatar processing failed.'); }
  onStage?.(stage, true);

  stage = 'PNG encoded'; onStage?.(stage, false);
  let png: Uint8Array;
  try { png = encodeAvatarPng(pixels); }
  catch { fail('image-encoding-failed', stage, 'Avatar PNG encoding failed.'); }
  if (png.length > MAX_AVATAR_PNG_BYTES) {
    try { png = encodeAvatarPng(quantize(pixels, 5)); }
    catch { fail('image-encoding-failed', stage, 'Avatar PNG encoding failed.'); }
  }
  if (png.length > MAX_AVATAR_PNG_BYTES) {
    try { png = encodeAvatarPng(quantize(pixels, 4)); }
    catch { fail('image-encoding-failed', stage, 'Avatar PNG encoding failed.'); }
  }
  onStage?.(stage, true);

  stage = 'Avatar size validated'; onStage?.(stage, false);
  if (png.length > MAX_AVATAR_PNG_BYTES) fail('too-large', stage, 'Avatar PNG exceeds the byte limit.');
  const outputHeader = readPngHeader(png);
  try { validatePngChunks(png); }
  catch { fail('image-encoding-failed', stage, 'Avatar PNG checksum is invalid.'); }
  if (outputHeader.width !== AVATAR_SIZE || outputHeader.height !== AVATAR_SIZE || ![3, 4, 6].includes(outputHeader.colorType)) {
    fail('image-encoding-failed', stage, 'Avatar PNG dimensions or transparency are invalid.');
  }
  try {
    const outputPixels = new Uint8Array(UPNG.toRGBA8(UPNG.decode(toArrayBuffer(png)))[0]);
    const hasAntialiasedEdge = outputPixels.some((value, index) => index % 4 === 3 && value > 0 && value < 255);
    if (outputPixels.length !== AVATAR_SIZE * AVATAR_SIZE * 4 || outputPixels[3] !== 0 || !hasAntialiasedEdge) {
      fail('image-encoding-failed', stage, 'Avatar PNG transparency is invalid.');
    }
  } catch { fail('image-encoding-failed', stage, 'Avatar PNG could not be validated.'); }
  onStage?.(stage, true);

  stage = 'Avatar Base64 encoded'; onStage?.(stage, false);
  let dataUrl: string;
  try { dataUrl = `data:image/png;base64,${encodeBase64(png)}`; }
  catch { fail('image-encoding-failed', stage, 'Avatar Base64 encoding failed.'); }
  onStage?.(stage, true);
  return { dataUrl, metrics: { sourceBytes: bytes.length, pngBytes: png.length, base64Chars: dataUrl.length - 'data:image/png;base64,'.length } };
}

export function processAvatarDataUri(source: string, onStage?: StageReporter): AvatarResult {
  const match = DATA_URI.exec(source);
  if (!match) fail('unsupported-format', 'Photo format validated', 'Source image format is not supported.');
  if (match[2].length > Math.ceil(MAX_SOURCE_IMAGE_BYTES * 4 / 3) + 4) fail('too-large', 'Photo format validated', 'Source image size exceeds the byte limit.');
  let bytes: Uint8Array;
  try { bytes = decodeBase64(match[2]); }
  catch { fail('unsupported-format', 'Photo format validated', 'Source image data is invalid.'); }
  return processAvatarBytes(bytes, match[1], onStage);
}

export function processAvatarInput(source: string | AvatarInput, onStage?: StageReporter): AvatarResult {
  return typeof source === 'string'
    ? processAvatarDataUri(source, onStage)
    : processAvatarBytes(source.bytes, source.mimeType, onStage);
}
