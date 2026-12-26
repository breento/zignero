import type { OrganizationConfig } from './types';

export const defaultConfig: OrganizationConfig = {
  organizationName: 'Northstar Studio', website: 'https://northstar.example', defaultAddress: '24 Harbor Lane, 3011 AA Rotterdam',
  logo: '/assets/logo.png', accentColor: '#526E7B', contactStyle: 'icons', defaultGreeting: 'Kind regards,', template: 'compact',
  avatarWidth: 64, avatarHeight: 64, logoWidth: 150, logoHeight: 43,
  typography: { fontFamily: 'Aptos', greetingSizePt: 12, nameSizePt: 12, roleSizePt: 10, contactSizePt: 10, textColor: '#26363D', secondaryTextColor: '#52666E' },
  insertion: { automatic: false, newMessages: true, replies: true, forwards: true }, debug: false
};

export function validateConfig(value: unknown): OrganizationConfig {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('Organization configuration must be an object.');
  const v = value as Record<string, unknown>;
  const text = (key: string) => { if (typeof v[key] !== 'string' || !v[key]) throw new Error(`Invalid organization setting: ${key}`); return v[key] as string; };
  const dimension = (key: string) => { const n = v[key]; if (typeof n !== 'number' || !Number.isInteger(n) || n < 16 || n > 512) throw new Error(`Invalid image dimension: ${key}`); return n; };
  if (v.template !== 'compact') throw new Error('Unsupported signature template.');
  const website = typeof v.website === 'string' && v.website.trim() ? validateUrl(v.website.trim()) : undefined;
  let logo: string | undefined;
  if (typeof v.logo === 'string' && v.logo.trim()) {
    try { logo = validateUrl(v.logo.trim(), true); } catch { logo = undefined; }
  }
  const accentColor = typeof v.accentColor === 'string' ? v.accentColor : typeof v.primaryColor === 'string' ? v.primaryColor : defaultConfig.accentColor;
  if (!/^#[\da-fA-F]{6}$/.test(accentColor)) throw new Error('Invalid accent color.');
  const contactStyle = v.contactStyle === undefined ? defaultConfig.contactStyle : v.contactStyle;
  if (contactStyle !== 'icons' && contactStyle !== 'bullets' && contactStyle !== 'none') throw new Error('Invalid contact style.');

  const typographyInput = v.typography === undefined ? {} : v.typography;
  if (!typographyInput || typeof typographyInput !== 'object' || Array.isArray(typographyInput)) throw new Error('Invalid typography settings.');
  const typography = { ...defaultConfig.typography, ...(typographyInput as Record<string, unknown>) };
  if (!['Aptos', 'Arial', 'Calibri', 'Tahoma', 'Verdana', 'Georgia', 'Times New Roman'].includes(String(typography.fontFamily))) throw new Error('Invalid typography font.');
  for (const key of ['greetingSizePt', 'nameSizePt', 'roleSizePt', 'contactSizePt'] as const) {
    const size = typography[key];
    if (typeof size !== 'number' || !Number.isFinite(size) || size < 7 || size > 24) throw new Error(`Invalid typography size: ${key}`);
  }
  for (const key of ['textColor', 'secondaryTextColor'] as const) {
    if (typeof typography[key] !== 'string' || !/^#[\da-fA-F]{6}$/.test(typography[key])) throw new Error(`Invalid typography color: ${key}`);
  }

  const insertionInput = v.insertion === undefined ? {} : v.insertion;
  if (!insertionInput || typeof insertionInput !== 'object' || Array.isArray(insertionInput)) throw new Error('Invalid insertion settings.');
  const insertion = { ...defaultConfig.insertion, ...(insertionInput as Record<string, unknown>) };
  for (const key of ['automatic', 'newMessages', 'replies', 'forwards'] as const) if (typeof insertion[key] !== 'boolean') throw new Error(`Invalid insertion setting: ${key}`);
  const debug = v.debug === undefined ? defaultConfig.debug : v.debug;
  if (typeof debug !== 'boolean') throw new Error('Invalid debug setting.');

  return {
    organizationName: text('organizationName'), website, defaultAddress: text('defaultAddress'), logo, accentColor,
    contactStyle, defaultGreeting: text('defaultGreeting'), template: 'compact', avatarWidth: dimension('avatarWidth'),
    avatarHeight: dimension('avatarHeight'), logoWidth: dimension('logoWidth'), logoHeight: dimension('logoHeight'),
    typography: typography as OrganizationConfig['typography'], insertion: insertion as OrganizationConfig['insertion'], debug
  };
}

export function validateUrl(value: string, allowRelative = false): string {
  if (/[\\\u0000-\u001f]/.test(value)) throw new Error('Only HTTPS URLs and same-origin asset paths are allowed.');
  if (allowRelative && value.startsWith('/') && !value.startsWith('//') && !/%(?:2f|5c)/i.test(value)) return value;
  try {
    const url = new URL(value);
    if (url.protocol === 'https:' && url.hostname && !url.username && !url.password) return url.href;
  } catch { /* invalid */ }
  throw new Error('Only HTTPS URLs and same-origin asset paths are allowed.');
}
