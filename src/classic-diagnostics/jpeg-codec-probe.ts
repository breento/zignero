import { decodeJpeg } from '@jimp/jpeg-js';

interface ComposeEvent { completed(): void }

function jpegModuleLoaded(): boolean {
  try {
    decodeJpeg(new Uint8Array(0));
    return false;
  } catch {
    // The empty input is intentionally invalid; reaching the decoder proves the module is callable.
    return true;
  }
}

export function onNewMessageComposeHandler(event: ComposeEvent): void {
  let completed = false;
  const finish = () => {
    if (completed) return;
    completed = true;
    try { event.completed(); } catch { /* The runtime may already have expired. */ }
  };

  try {
    const body = Office.context.mailbox?.item?.body;
    if (!body || typeof body.setSignatureAsync !== 'function') { finish(); return; }
    const textDecoderState = typeof TextDecoder === 'function' ? 'available' : 'missing';
    const textEncoderState = typeof TextEncoder === 'function' ? 'available' : 'missing';
    const html = `<div style="font-family:Arial,sans-serif;font-size:12pt;color:#26363D;">Zignero – Classic Outlook JPEG module test ${jpegModuleLoaded() ? 'successful' : 'unavailable'}<br />TextDecoder: ${textDecoderState}<br />TextEncoder: ${textEncoderState}</div>`;
    body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, () => finish());
  } catch {
    finish();
  }
}

if (typeof Office !== 'undefined' && typeof Office.actions?.associate === 'function') {
  Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
  try { void Office.onReady().catch(() => undefined); } catch { /* Synchronous event registration remains active. */ }
}
