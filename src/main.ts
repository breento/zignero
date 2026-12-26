import './style.css';
import { fetchProfile, type PhotoDiagnostic } from './auth/graph';
import { defaultConfig, validateConfig } from './signature/config';
import { prepareSignatureAssets, type PhotoIssue } from './signature/images';
import { renderSignature } from './signature/engine';
import type { UserProfile } from './signature/types';
import { insertSignature } from './outlook/insert';
const status = document.querySelector<HTMLElement>('#status')!;
const statusDot = document.querySelector<HTMLElement>('#status-dot')!;
const message = document.querySelector<HTMLElement>('#message')!;
const preview = document.querySelector<HTMLElement>('#preview')!;
const insertButton = document.querySelector<HTMLButtonElement>('#insert')!;
const refreshButton = document.querySelector<HTMLButtonElement>('#refresh')!;
let config = defaultConfig; let profile: UserProfile | undefined;
function tell(text: string, error = false) { message.textContent = text; message.classList.toggle('error', error); }
function photoMessage(diagnostic: PhotoIssue): string {
  const messages: Record<PhotoIssue, string> = {
    'not-found': 'Photo not available: Microsoft 365 returned no profile photo.',
    'graph-request-failed': 'Graph request failed while retrieving the profile photo.',
    'unsupported-format': 'Unsupported profile photo format; the avatar was omitted.',
    'too-large': 'Profile photo is too large to embed; the avatar was omitted.',
    'image-decode-failed': 'Profile photo decoding failed; the avatar was omitted.',
    'image-processing-failed': 'Profile photo processing failed; the avatar was omitted.',
    'image-encoding-failed': 'Profile photo encoding failed; the avatar was omitted.',
    'signature-size-exceeded': 'Signature size limit exceeded; the avatar was omitted.'
  };
  return messages[diagnostic];
}
function kilobytes(bytes: number): string { return `${(bytes / 1024).toFixed(1)} KB`; }
async function load(): Promise<void> {
  refreshButton.disabled = true; insertButton.disabled = true; status.textContent = 'Loading Microsoft 365 profile…'; statusDot.className = 'dot loading'; tell('');
  try {
    const response = await fetch(`${import.meta.env.BASE_URL}config.json`); config = validateConfig(await response.json());
    const graph = await fetchProfile({ includePhotoDataUrl: false });
    const prepared = await prepareSignatureAssets(graph.profile, config);
    profile = prepared.profile; config = prepared.config;
    preview.innerHTML = renderSignature(profile, config); status.textContent = `Connected as ${profile.displayName}`; statusDot.className = 'dot connected';
    const issue = graph.photoDiagnostic !== 'available' ? graph.photoDiagnostic : prepared.photoIssue;
    if (issue) tell(photoMessage(issue));
    else if (config.debug && prepared.photoMetrics) tell(`Avatar: ${kilobytes(prepared.photoMetrics.sourceBytes)} source → ${kilobytes(prepared.photoMetrics.pngBytes)} PNG, ${kilobytes(prepared.photoMetrics.base64Chars)} Base64; signature HTML ${prepared.signatureHtmlChars.toLocaleString()} characters.`);
    insertButton.disabled = false;
  } catch (error) {
    status.textContent = 'Not connected'; statusDot.className = 'dot disconnected';
    const text = error instanceof Error ? error.message : 'Could not load profile.';
    tell(text.includes('30,000 characters') ? 'Signature size limit exceeded. Reduce profile details or template content.' : text, true);
  }
  refreshButton.disabled = false;
}
async function start(): Promise<void> {
  let officeReady = false;
  const initializationTimer = window.setTimeout(() => {
    if (officeReady) return;
    status.textContent = 'Outlook initialization timed out';
    statusDot.className = 'dot disconnected';
    tell('Office.js has not initialized. Check that Outlook can load Microsoft Office.js resources, then reload this pane.', true);
  }, 10_000);
  try {
    const info = await Office.onReady();
    officeReady = true;
    window.clearTimeout(initializationTimer);
    if (info.host !== Office.HostType.Outlook) { status.textContent = 'Open this add-in in Outlook'; statusDot.className = 'dot disconnected'; tell('The task pane is available only in Outlook compose windows.', true); return; }
    if (!Office.context.mailbox?.item) { status.textContent = 'Open an email draft'; tell('Open or create an email draft to use the signature add-in.', true); }
    await load();
  } catch {
    officeReady = true;
    window.clearTimeout(initializationTimer);
    status.textContent = 'Outlook initialization failed';
    statusDot.className = 'dot disconnected';
    tell('Office.js could not initialize. Reload Outlook and check access to Microsoft Office.js resources.', true);
  }
}
insertButton.addEventListener('click', async () => { if (!profile) return; insertButton.disabled = true; try { await insertSignature(renderSignature(profile, config)); tell('Signature inserted or updated.'); } catch (error) { tell(error instanceof Error ? error.message : 'Signature insertion failed.', true); } finally { insertButton.disabled = false; } });
refreshButton.addEventListener('click', () => void load());
void start();
