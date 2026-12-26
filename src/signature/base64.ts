const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
const values = new Int16Array(128).fill(-1);
for (let index = 0; index < alphabet.length; index++) values[alphabet.charCodeAt(index)] = index;

export function encodeBase64(bytes: Uint8Array): string {
  const chunks: string[] = [];
  for (let offset = 0; offset < bytes.length; offset += 3) {
    const first = bytes[offset];
    const hasSecond = offset + 1 < bytes.length;
    const hasThird = offset + 2 < bytes.length;
    const second = hasSecond ? bytes[offset + 1] : 0;
    const third = hasThird ? bytes[offset + 2] : 0;
    chunks.push(
      alphabet[first >> 2] +
      alphabet[((first & 3) << 4) | (second >> 4)] +
      (hasSecond ? alphabet[((second & 15) << 2) | (third >> 6)] : '=') +
      (hasThird ? alphabet[third & 63] : '=')
    );
  }
  return chunks.join('');
}

export function decodeBase64(value: string): Uint8Array {
  if (!/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value) && !/^[A-Za-z0-9+/]+$/.test(value)) {
    throw new Error('Invalid Base64 data.');
  }
  const unpadded = value.replace(/=+$/, '');
  if (unpadded.length % 4 === 1) throw new Error('Invalid Base64 data.');
  const output = new Uint8Array(Math.floor(unpadded.length * 6 / 8));
  let accumulator = 0;
  let bitCount = 0;
  let outputIndex = 0;
  for (let index = 0; index < unpadded.length; index++) {
    const code = unpadded.charCodeAt(index);
    const decoded = code < values.length ? values[code] : -1;
    if (decoded < 0) throw new Error('Invalid Base64 data.');
    accumulator = (accumulator << 6) | decoded;
    bitCount += 6;
    if (bitCount >= 8) {
      bitCount -= 8;
      output[outputIndex++] = (accumulator >> bitCount) & 255;
    }
  }
  return output;
}
