import { describe, expect, it } from 'vitest';
import { decodeJpeg, encodeJpeg } from '@jimp/jpeg-js';
import UPNG from '@upng/upng-js/dist/UPNG.esm.js';
import { decodeBase64, encodeBase64 } from '../src/signature/base64';
import { AvatarProcessingError, processAvatarBytes, processAvatarDataUri } from '../src/signature/avatar-pixels';

function pixels(width: number, height: number, transparent = false): Uint8Array {
  const data = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const index = (y * width + x) * 4;
      data[index] = (x * 17 + y * 3) & 255;
      data[index + 1] = (y * 19 + x * 5) & 255;
      data[index + 2] = (x * y * 7) & 255;
      data[index + 3] = transparent && x < width / 2 ? 80 : 255;
    }
  }
  return data;
}

function pngUri(width: number, height: number, alpha = false): string {
  const encoded = new Uint8Array(UPNG.encode([pixels(width, height, alpha).buffer as ArrayBuffer], width, height, 0));
  return `data:image/png;base64,${encodeBase64(encoded)}`;
}

function decodePng(bytes: Uint8Array): { width: number; height: number; colorType: number; data: Uint8Array } {
  const decoded = UPNG.decode(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
  return { width: decoded.width, height: decoded.height, colorType: decoded.ctype, data: new Uint8Array(UPNG.toRGBA8(decoded)[0]) };
}

function jpegUri(width: number, height: number): string {
  const data = encodeJpeg({ width, height, data: pixels(width, height) }, { quality: 82 });
  return `data:image/jpeg;base64,${encodeBase64(data)}`;
}

describe('browser-independent avatar processing', () => {
  it('decodes JPEG, center-crops and returns an embedded transparent 64x64 PNG', () => {
    const result = processAvatarDataUri(jpegUri(120, 80));
    const png = decodeBase64(result.dataUrl.split(',')[1]);
    const decoded = decodePng(png);
    expect(decoded.width).toBe(64);
    expect(decoded.height).toBe(64);
    expect([3, 4, 6]).toContain(decoded.colorType);
    expect(decoded.data[(32 * 64 + 32) * 4 + 3]).toBeGreaterThan(240);
    expect(decoded.data[3]).toBe(0);
    expect(decoded.data[((63 * 64 + 63) * 4) + 3]).toBe(0);
    expect(result.metrics.pngBytes).toBe(png.length);
    expect(png.length).toBeLessThanOrEqual(8 * 1024);
  });

  it('accepts raw Uint8Array input without a data URI or browser conversion APIs', () => {
    const dataUri = jpegUri(96, 96);
    const bytes = decodeBase64(dataUri.slice(dataUri.indexOf(',') + 1));
    const result = processAvatarBytes(bytes, 'image/jpeg');
    expect(result.dataUrl.startsWith('data:image/png;base64,')).toBe(true);
    expect(result.metrics.sourceBytes).toBe(bytes.length);
  });

  it('decodes transparent PNG input and preserves source alpha inside the circular mask', () => {
    const result = processAvatarDataUri(pngUri(96, 96, true));
    const decoded = decodePng(decodeBase64(result.dataUrl.split(',')[1]));
    expect(decoded.width).toBe(64);
    expect(decoded.data[3]).toBe(0);
    expect(decoded.data[(32 * 64 + 16) * 4 + 3]).toBeLessThan(160);
    expect(decoded.data[(32 * 64 + 48) * 4 + 3]).toBeGreaterThan(240);
  });

  it('applies antialiasing at the circle edge and keeps corners transparent', () => {
    const result = processAvatarDataUri(pngUri(96, 96));
    const decoded = decodePng(decodeBase64(result.dataUrl.split(',')[1]));
    const alphas: number[] = [];
    for (let y = 0; y < 64; y++) for (let x = 0; x < 64; x++) {
      const alpha = decoded.data[(y * 64 + x) * 4 + 3];
      if (alpha > 0 && alpha < 255) alphas.push(alpha);
    }
    expect(alphas.length).toBeGreaterThan(0);
    expect(decoded.data[3]).toBe(0);
    expect(decoded.data[(32 * 64 + 32) * 4 + 3]).toBe(255);
  });

  it('keeps a high-colour-detail avatar under the existing 8 KB output limit', () => {
    const data = new Uint8Array(96 * 96 * 4);
    let seed = 41;
    for (let index = 0; index < data.length; index += 4) {
      seed = (seed * 1664525 + 1013904223) >>> 0;
      data[index] = seed & 255; data[index + 1] = (seed >>> 8) & 255; data[index + 2] = (seed >>> 16) & 255; data[index + 3] = 255;
    }
    const input = encodeJpeg({ width: 96, height: 96, data }, { quality: 85 });
    const result = processAvatarBytes(input, 'image/jpeg');
    expect(result.metrics.pngBytes).toBeLessThanOrEqual(8 * 1024);
    const output = decodePng(decodeBase64(result.dataUrl.split(',')[1]));
    const opaquePixels = Array.from({ length: 64 * 64 }, (_, index) => index * 4).filter((index) => output.data[index + 3] === 255);
    expect(opaquePixels.length).toBeGreaterThan(0);
    expect(opaquePixels.every((index) => (output.data[index] & 7) === 0 && (output.data[index + 1] & 7) === 0 && (output.data[index + 2] & 7) === 0)).toBe(true);
    expect(output.data[3]).toBe(0);
    expect(Array.from({ length: 64 * 64 }, (_, index) => output.data[index * 4 + 3]).some((alpha) => alpha > 0 && alpha < 255)).toBe(true);
  });

  it('reports the processing stages without exposing source data', () => {
    const stages: Array<[string, boolean]> = [];
    const result = processAvatarDataUri(jpegUri(96, 96), (stage, succeeded) => stages.push([stage, succeeded]));
    expect(stages.filter(([, succeeded]) => succeeded).map(([stage]) => stage)).toEqual([
      'Photo format validated', 'Photo decoded', 'Avatar resized and masked', 'PNG encoded', 'Avatar size validated', 'Avatar Base64 encoded'
    ]);
    expect(result.dataUrl).not.toContain('undefined');
  });

  it('rejects invalid formats and corrupted JPEG/PNG safely', () => {
    expect(() => processAvatarDataUri('data:image/gif;base64,AAAA')).toThrow(AvatarProcessingError);
    expect(() => processAvatarDataUri('data:image/jpeg;base64,AAAA')).toThrow(AvatarProcessingError);
    const brokenPng = encodeBase64(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0]));
    expect(() => processAvatarDataUri(`data:image/png;base64,${brokenPng}`)).toThrow(AvatarProcessingError);
    expect(() => decodeJpeg(new Uint8Array([0xff, 0xd8, 0xff]))).toThrow();
  });

  it('rejects PNG chunks with invalid CRC before decoding', () => {
    const bytes = decodeBase64(pngUri(8, 8).split(',')[1]);
    bytes[20] ^= 1;
    expect(() => processAvatarBytes(bytes, 'image/png')).toThrow(AvatarProcessingError);
  });

  it('rejects oversized sources and image dimensions before pixel decoding', () => {
    const tooManyBytes = `data:image/jpeg;base64,${'A'.repeat(Math.ceil(512_001 * 4 / 3))}`;
    expect(() => processAvatarDataUri(tooManyBytes)).toThrow(/byte limit/);
    const valid = decodeBase64(pngUri(2, 2).split(',')[1]);
    valid[16] = 0x00; valid[17] = 0x40; valid[18] = 0x42; valid[19] = 0x40;
    expect(() => processAvatarDataUri(`data:image/png;base64,${encodeBase64(valid)}`)).toThrow(/pixel limit/);
  });

  it('round-trips the final Base64 without browser or Node globals', () => {
    const result = processAvatarDataUri(pngUri(64, 64));
    const outputBytes = decodeBase64(result.dataUrl.split(',')[1]);
    expect(encodeBase64(outputBytes)).toBe(result.dataUrl.split(',')[1]);
    expect(result.metrics.sourceBytes).toBeGreaterThan(0);
  });
});
