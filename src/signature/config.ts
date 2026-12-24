import type { OrganizationConfig } from './types';
export const defaultConfig: OrganizationConfig = {
  organizationName: 'Northstar Studio', website: 'https://northstar.example', defaultAddress: '24 Harbor Lane, 3011 AA Rotterdam',
  logo: '/assets/logo.png', accentColor: '#526E7B', contactStyle: 'icons', defaultGreeting: 'Kind regards,', template: 'compact',
  avatarWidth: 64, avatarHeight: 64, logoWidth: 150, logoHeight: 43
};
export function validateConfig(value: unknown): OrganizationConfig {
  if (!value || typeof value !== 'object') throw new Error('Organization configuration must be an object.');
  const v = value as Record<string, unknown>;
  const text = (key: string) => { if (typeof v[key] !== 'string' || !v[key]) throw new Error(`Invalid organization setting: ${key}`); return v[key] as string; };
  const dimension = (key: string) => { const n = v[key]; if (typeof n !== 'number' || !Number.isInteger(n) || n < 16 || n > 512) throw new Error(`Invalid image dimension: ${key}`); return n; };
  if (v.template !== 'compact') throw new Error('Unsupported signature template.');
  const website = validateUrl(text('website'));
  const logo = validateUrl(text('logo'), true);
  const accentColor = typeof v.accentColor === 'string' ? v.accentColor : typeof v.primaryColor === 'string' ? v.primaryColor : defaultConfig.accentColor;
  if (!/^#[\da-fA-F]{6}$/.test(accentColor)) throw new Error('Invalid accent color.');
  const contactStyle = v.contactStyle === undefined ? defaultConfig.contactStyle : v.contactStyle;
  if (contactStyle !== 'icons' && contactStyle !== 'bullets' && contactStyle !== 'none') throw new Error('Invalid contact style.');
  return { organizationName: text('organizationName'), website, defaultAddress: text('defaultAddress'), logo, accentColor, contactStyle,
    defaultGreeting: text('defaultGreeting'), template: 'compact', avatarWidth: dimension('avatarWidth'), avatarHeight: dimension('avatarHeight'),
    logoWidth: dimension('logoWidth'), logoHeight: dimension('logoHeight') };
}
export function validateUrl(value: string, allowRelative = false): string {
  if (allowRelative && value.startsWith('/') && !value.startsWith('//')) return value;
  try { const url = new URL(value); if (url.protocol === 'https:') return url.href; } catch { /* invalid */ }
  throw new Error('Only HTTPS URLs and same-origin asset paths are allowed.');
}
