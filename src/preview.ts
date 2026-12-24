import './style.css';
import { defaultConfig, validateConfig } from './signature/config';
import { prepareSignatureAssets } from './signature/images';
import { renderSignature } from './signature/engine';
import type { UserProfile } from './signature/types';
const complete: UserProfile = { displayName: 'Alex Morgan', jobTitle: 'Customer Success Director', department: 'Client Partnerships', companyName: 'Northstar Studio', email: 'alex.morgan@northstar.example', businessPhones: ['+31 10 555 0180'], mobilePhone: '+31 6 1234 5678', streetAddress: '24 Harbor Lane', postalCode: '3011 AA', city: 'Rotterdam', photoDataUrl: '/assets/avatar.png' };
const missing: UserProfile = { displayName: 'Sam Lee', email: 'sam.lee@northstar.example' };
const long: UserProfile = { displayName: 'Alexandria Montgomery-Smith', jobTitle: 'International Customer Experience and Strategic Partnerships Lead', department: 'Global Operations', email: 'alexandria.montgomery-smith@northstar.example', businessPhones: ['+31 10 555 0180'], streetAddress: '9 International Boulevard', postalCode: '3011 AA', city: 'Rotterdam', photoDataUrl: '/assets/avatar.png' };
const profiles = { complete, missing, long };
const target = document.querySelector<HTMLElement>('#preview')!;
const picker = document.querySelector<HTMLSelectElement>('#scenario')!;
const stylePicker = document.querySelector<HTMLSelectElement>('#contact-style')!;
const narrow = document.querySelector<HTMLInputElement>('#narrow')!;
let organization = defaultConfig;
let preparedProfiles = new Map<string, UserProfile>();
let revision = 0;
async function render(): Promise<void> {
  const currentRevision = ++revision;
  target.classList.toggle('narrow', narrow.checked);
  try {
    const scenario = picker.value as keyof typeof profiles;
    let profile = preparedProfiles.get(scenario);
    if (!profile) {
      const prepared = await prepareSignatureAssets(profiles[scenario], organization);
      profile = prepared.profile; organization = prepared.config;
      preparedProfiles.set(scenario, profile);
    }
    if (currentRevision === revision) target.innerHTML = renderSignature(profile, { ...organization, contactStyle: stylePicker.value as typeof organization.contactStyle });
  } catch { if (currentRevision === revision) target.textContent = 'Preview images could not be loaded.'; }
}
async function initialize(): Promise<void> {
  try {
    const response = await fetch('/config.json');
    organization = validateConfig(await response.json());
    stylePicker.value = organization.contactStyle;
    await render();
  } catch { target.textContent = 'Preview configuration could not be loaded.'; }
}
picker.addEventListener('change', () => void render());
stylePicker.addEventListener('change', () => void render());
narrow.addEventListener('change', () => void render());
void initialize();
