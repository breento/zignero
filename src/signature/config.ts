import type { OrganizationConfig } from './types';
export const defaultConfig: OrganizationConfig = {
  organizationName: 'Northstar Studio', website: 'https://northstar.example', defaultAddress: '24 Harbor Lane, Rotterdam 3011 AA',
  logo: '/assets/logo.png', primaryColor: '#176b68', defaultGreeting: 'Kind regards,', template: 'compact',
  avatarWidth: 64, avatarHeight: 64, logoWidth: 112, logoHeight: 32
};
export function validateConfig(value: unknown): OrganizationConfig {
  if (!value || typeof value !== 'object') throw new Error('Organization configuration must be an object.');
  const v = value as Record<string, unknown>;
  const text = (key: string) => { if (typeof v[key] !== 'string' || !v[key]) throw new Error(`Invalid organization setting: ${key}`); return v[key] as string; };
  const dimension = (key: string) => { const n = v[key]; if (typeof n !== 'number' || !Number.isInteger(n) || n < 16 || n > 512) throw new Error(`Invalid image dimension: ${key}`); return n; };
  if (v.template !== 'compact') throw new Error('Unsupported signature template.');
  const website = validateUrl(text('website'));
  const logo = validateUrl(text('logo'), true);
  const primaryColor = text('primaryColor');
  if (!/^#[\da-fA-F]{6}$/.test(primaryColor)) throw new Error('Invalid primary color.');
  return { organizationName: text('organizationName'), website, defaultAddress: text('defaultAddress'), logo, primaryColor,
    defaultGreeting: text('defaultGreeting'), template: 'compact', avatarWidth: dimension('avatarWidth'), avatarHeight: dimension('avatarHeight'),
    logoWidth: dimension('logoWidth'), logoHeight: dimension('logoHeight') };
}
export function validateUrl(value: string, allowRelative = false): string {
  if (allowRelative && value.startsWith('/') && !value.startsWith('//')) return value;
  try { const url = new URL(value); if (url.protocol === 'https:') return url.href; } catch { /* invalid */ }
  throw new Error('Only HTTPS URLs and same-origin asset paths are allowed.');
}
