import './style.css';
import { fetchProfile } from './auth/graph';
import { defaultConfig, validateConfig } from './signature/config';
import { circularPngDataUrl, renderSignature } from './signature/engine';
import type { UserProfile } from './signature/types';
import { insertSignature } from './outlook/insert';
const status = document.querySelector<HTMLElement>('#status')!;
const message = document.querySelector<HTMLElement>('#message')!;
const preview = document.querySelector<HTMLElement>('#preview')!;
const insertButton = document.querySelector<HTMLButtonElement>('#insert')!;
const refreshButton = document.querySelector<HTMLButtonElement>('#refresh')!;
let config = defaultConfig; let profile: UserProfile | undefined;
function tell(text: string, error = false) { message.textContent = text; message.classList.toggle('error', error); }
async function load(): Promise<void> {
  refreshButton.disabled = true; insertButton.disabled = true; status.textContent = 'Loading Microsoft 365 profile…'; tell('');
  try {
    const response = await fetch('/config.json'); config = validateConfig(await response.json());
    profile = await fetchProfile();
    if (profile.photoDataUrl) { try { profile.photoDataUrl = await circularPngDataUrl(profile.photoDataUrl); } catch { profile.photoDataUrl = undefined; } }
    preview.innerHTML = renderSignature(profile, config); status.textContent = `Connected as ${profile.displayName}`; insertButton.disabled = false;
  } catch (error) { status.textContent = 'Not connected'; tell(error instanceof Error ? error.message : 'Could not load profile.', true); }
  refreshButton.disabled = false;
}
async function start(): Promise<void> {
  const info = await Office.onReady();
  if (info.host !== Office.HostType.Outlook) { status.textContent = 'Open this add-in in Outlook'; tell('The task pane is available only in Outlook compose windows.', true); return; }
  if (!Office.context.mailbox?.item) { status.textContent = 'Open an email draft'; tell('Open or create an email draft to use the signature add-in.', true); }
  await load();
}
insertButton.addEventListener('click', async () => { if (!profile) return; insertButton.disabled = true; try { await insertSignature(renderSignature(profile, config)); tell('Signature inserted or updated.'); } catch (error) { tell(error instanceof Error ? error.message : 'Signature insertion failed.', true); } finally { insertButton.disabled = false; } });
refreshButton.addEventListener('click', () => void load());
void start();
