import './style.css';
import { defaultConfig, validateConfig } from './signature/config';
import { renderSignature } from './signature/engine';
import type { UserProfile } from './signature/types';
const complete: UserProfile = { displayName: 'Alex Morgan', jobTitle: 'Customer Success Director', department: 'Client Partnerships', companyName: 'Northstar Studio', email: 'alex.morgan@northstar.example', businessPhones: ['+31 10 555 0180'], mobilePhone: '+31 6 1234 5678', officeLocation: 'Rotterdam', streetAddress: '24 Harbor Lane', postalCode: '3011 AA', city: 'Rotterdam', photoDataUrl: '/assets/avatar.png' };
const missing: UserProfile = { displayName: 'Sam Lee', email: 'sam.lee@northstar.example' };
const long: UserProfile = { displayName: 'Alexandria Montgomery-Smith', jobTitle: 'International Customer Experience and Strategic Partnerships Lead', department: 'Global Operations', email: 'alexandria.montgomery-smith@northstar.example', businessPhones: ['+31 10 555 0180'], city: 'Rotterdam', photoDataUrl: '/assets/avatar.png' };
const profiles = { complete, missing, long };
const target = document.querySelector<HTMLElement>('#preview')!;
const picker = document.querySelector<HTMLSelectElement>('#scenario')!;
async function render(): Promise<void> { try { const response = await fetch('/config.json'); const config = validateConfig(await response.json()); target.innerHTML = renderSignature(profiles[picker.value as keyof typeof profiles], { ...defaultConfig, ...config }); } catch { target.textContent = 'Preview configuration could not be loaded.'; } }
picker.addEventListener('change', () => void render()); void render();
