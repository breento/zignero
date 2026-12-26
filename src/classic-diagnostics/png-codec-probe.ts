import UPNG from '@upng/upng-js/dist/UPNG.esm.js';
import { encodeBase64 } from '../signature/base64';

interface ComposeEvent { completed(): void }

const WIDTH = 16;
const HEIGHT = 16;
const MAX_PNG_BYTES = 8 * 1024;

function makeSyntheticPixels(): Uint8Array {
  const pixels = new Uint8Array(WIDTH * HEIGHT * 4);
  for (let y = 0; y < HEIGHT; y++) {
    for (let x = 0; x < WIDTH; x++) {
      const offset = (y * WIDTH + x) * 4;
      pixels[offset] = 38 + x * 8;
      pixels[offset + 1] = 90 + y * 7;
      pixels[offset + 2] = 190;
      pixels[offset + 3] = x === 0 && y === 0 ? 0 : (x === 8 && y === 8 ? 128 : 255);
    }
  }
  return pixels;
}

function createPngDataUri(markSuccessful: (stage: string) => void): string {
  const source = makeSyntheticPixels();
  let stage = 'PNG encoding';
  try {
    const encoded = UPNG.encode([source.buffer as ArrayBuffer], WIDTH, HEIGHT, 0);
    if (!(encoded instanceof ArrayBuffer)) throw new Error('invalid-encoding');
    if (encoded.byteLength === 0 || encoded.byteLength > MAX_PNG_BYTES) {
      stage = 'PNG size validation';
      throw new Error('size-limit');
    }
    markSuccessful('PNG encoded and size validated');

    stage = 'PNG decoding';
    const decoded = UPNG.decode(encoded);
    if (decoded.width !== WIDTH || decoded.height !== HEIGHT) throw new Error('dimensions');
    const rgba = new Uint8Array(UPNG.toRGBA8(decoded)[0]);
    markSuccessful('PNG decoded to RGBA');
    const transparentCorner = rgba[3] === 0;
    const partialAlpha = rgba[(8 * WIDTH + 8) * 4 + 3] === 128;
    const opaquePixel = rgba[(4 * WIDTH + 4) * 4 + 3] === 255;
    if (rgba.length !== WIDTH * HEIGHT * 4 || !transparentCorner || !partialAlpha || !opaquePixel) {
      throw new Error('roundtrip');
    }
    markSuccessful('PNG dimensions and transparency validated');

    stage = 'PNG Base64 encoding';
    const base64 = encodeBase64(new Uint8Array(encoded));
    if (!base64.startsWith('iVBOR')) throw new Error('base64');
    markSuccessful('PNG Base64 encoded');
    return `data:image/png;base64,${base64}`;
  } catch {
    throw new Error(stage);
  }
}

export function onNewMessageComposeHandler(event: ComposeEvent): void {
  let completed = false;
  let lastSuccessfulStage = 'PNG module loaded';
  const finish = () => {
    if (completed) return;
    completed = true;
    try { event.completed(); } catch { /* The runtime may already have expired. */ }
  };

  try {
    const body = Office.context.mailbox?.item?.body;
    if (!body || typeof body.setSignatureAsync !== 'function') { finish(); return; }
    const dataUri = createPngDataUri((stage) => { lastSuccessfulStage = stage; });
    const html = `<div style="font-family:Arial,sans-serif;font-size:12pt;color:#26363D;">Zignero – Classic Outlook PNG codec test successful<br /><img src="${dataUri}" width="64" height="64" alt="Synthetic transparent PNG" /></div>`;
    body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, () => finish());
  } catch (error) {
    const failureStage = error instanceof Error ? error.message : 'PNG processing';
    const safeStage = ['PNG encoding', 'PNG decoding', 'PNG size validation', 'PNG Base64 encoding'].includes(failureStage)
      ? failureStage
      : 'PNG processing';
    const html = `<div style="font-family:Arial,sans-serif;font-size:12pt;color:#26363D;">Zignero – Classic Outlook PNG codec test failed<br />Last successful stage: ${lastSuccessfulStage}<br />Failure stage: ${safeStage}<br />Error category: png-probe-failed</div>`;
    try {
      const body = Office.context.mailbox?.item?.body;
      if (body && typeof body.setSignatureAsync === 'function') {
        body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, () => finish());
        return;
      }
    } catch { /* Fall through to the single completion path. */ }
    finish();
  }
}

if (typeof Office !== 'undefined' && typeof Office.actions?.associate === 'function') {
  Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
  try { void Office.onReady().catch(() => undefined); } catch { /* Keep synchronous event registration. */ }
}
