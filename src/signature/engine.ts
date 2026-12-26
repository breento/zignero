import template from './template.html?raw';
import type { OrganizationConfig, UserProfile } from './types';
import { validateUrl } from './config';
import { contactIconDataUri, type ContactIconName } from './icons';
const MAX_HTML = 30_000;
const MAX_IMAGE_DATA = 256_000;

export function escapeHtml(input: string): string {
  return input.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!);
}
function imageSource(src: string): string {
  if (src.length > MAX_IMAGE_DATA || !/^data:image\/png;base64,[A-Za-z0-9+/]+={0,2}$/.test(src)) throw new Error('Signature images must be embedded PNG data and within the image size limit.');
  return src;
}
function cleanPhone(value: string): { display: string; href: string } | undefined {
  const display = value.trim();
  const digits = display.replace(/[\s().-]/g, '');
  if (!/^\+?\d{6,15}$/.test(digits)) return undefined;
  return { display, href: `tel:${digits}` };
}
function validEmail(value: string): string | undefined {
  const email = value.trim();
  if (email.length > 254 || !/^[A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?(?:\.[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?)+$/i.test(email)) return undefined;
  return email;
}
function lineHeightPt(fontSizePt: number): string { return (fontSizePt * 1.35).toFixed(2); }
function formatAddress(profile: UserProfile, fallback: string): string {
  let street = profile.streetAddress?.trim() || '';
  const city = profile.city?.trim() || '';
  if (street && city) street = street.replace(new RegExp(`(?:,\\s*|\\s+)${escapeRegExp(city)}$`, 'i'), '').trim();
  const locality = [profile.postalCode?.trim(), city].filter(Boolean).join(' ');
  const parts = [street, locality].filter(Boolean);
  return parts.length ? parts.join(', ') : fallback.trim();
}
function escapeRegExp(value: string): string { return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
interface Contact { icon: ContactIconName; value: string; href?: string }
function contactsFor(profile: UserProfile, config: OrganizationConfig): Contact[] {
  const contacts: Contact[] = [];
  const seenPhones = new Set<string>();
  const addPhone = (raw: string | undefined, icon: 'businessPhone' | 'mobilePhone') => {
    if (!raw) return;
    const phone = cleanPhone(raw);
    if (!phone || seenPhones.has(phone.href)) return;
    seenPhones.add(phone.href);
    contacts.push({ icon, value: phone.display, href: phone.href });
  };
  for (const phone of profile.businessPhones ?? []) addPhone(phone, 'businessPhone');
  addPhone(profile.mobilePhone, 'mobilePhone');
  const email = profile.email ? validEmail(profile.email) : undefined;
  if (email) contacts.push({ icon: 'email', value: email, href: `mailto:${encodeURIComponent(email).replace(/%40/i, '@')}` });
  if (config.website) {
    const website = validateUrl(config.website);
    contacts.push({ icon: 'website', value: website.replace(/^https:\/\//i, '').replace(/\/$/, ''), href: website });
  }
  const address = formatAddress(profile, config.defaultAddress);
  if (address) contacts.push({ icon: 'address', value: address });
  return contacts;
}
function renderContacts(profile: UserProfile, config: OrganizationConfig): string {
  const entries = contactsFor(profile, config);
  if (!entries.length) return '';
  const { typography } = config;
  const rows = entries.map(({ icon, value, href }) => {
    const contactLineHeight = lineHeightPt(typography.contactSizePt);
    const symbol = config.contactStyle === 'icons'
      ? `<img src="${contactIconDataUri(icon)}" width="12" height="12" alt="" style="display:block;width:12px;height:12px;border:0;" />`
      : config.contactStyle === 'bullets' ? `<span style="color:${config.accentColor};font-size:${typography.contactSizePt}pt;font-weight:bold;line-height:1;">&#8226;</span>` : '';
    const marker = symbol ? `<td width="18" valign="middle" style="width:18px;padding:0 4.5pt 2.25pt 0;vertical-align:middle;font-size:${typography.contactSizePt}pt;line-height:${contactLineHeight}pt;mso-line-height-rule:exactly;">${symbol}</td>` : '';
    const text = href
      ? `<a href="${escapeHtml(href)}" style="color:${config.accentColor};text-decoration:none;word-break:break-all;overflow-wrap:anywhere;">${escapeHtml(value)}</a>`
      : `<span style="word-break:break-all;overflow-wrap:anywhere;">${escapeHtml(value)}</span>`;
    return `<tr>${marker}<td valign="middle" style="padding:0 0 2.25pt 0;vertical-align:middle;font-size:${typography.contactSizePt}pt;line-height:${contactLineHeight}pt;mso-line-height-rule:exactly;">${text}</td></tr>`;
  }).join('');
  return `<tr><td style="padding:6pt 0 0 0;"><table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;mso-table-lspace:0pt;mso-table-rspace:0pt;font-family:${fontStack(typography.fontFamily)};font-size:${typography.contactSizePt}pt;">${rows}</table></td></tr>`;
}
function fontStack(font: OrganizationConfig['typography']['fontFamily']): string {
  return font === 'Aptos' ? 'Aptos, Arial, sans-serif' : `${font}, Arial, sans-serif`;
}
export function renderSignature(profile: UserProfile, config: OrganizationConfig, htmlTemplate = template): string {
  if (htmlTemplate.length > MAX_HTML) throw new Error('Signature template is too large.');
  const { typography } = config;
  const font = fontStack(typography.fontFamily);
  const name = escapeHtml(profile.displayName || 'Your name');
  const roleText = [profile.jobTitle, profile.department].filter((value): value is string => Boolean(value?.trim())).map((value) => escapeHtml(value.trim())).join(' · ');
  const role = roleText ? `<tr><td style="padding:1.5pt 0 0 0;color:${typography.secondaryTextColor};font-size:${typography.roleSizePt}pt;line-height:${lineHeightPt(typography.roleSizePt)}pt;mso-line-height-rule:exactly;">${roleText}</td></tr>` : '';
  const contacts = renderContacts(profile, config);
  const avatar = profile.photoDataUrl ? `<td valign="top" style="vertical-align:top;padding:1px 14px 0 0;"><img src="${imageSource(profile.photoDataUrl)}" width="${config.avatarWidth}" height="${config.avatarHeight}" alt="Profile photo" style="display:block;width:${config.avatarWidth}px;height:${config.avatarHeight}px;border:0;" /></td>` : '';
  const logoImage = config.logo ? `<img src="${escapeHtml(imageSource(config.logo))}" width="${config.logoWidth}" height="${config.logoHeight}" alt="${escapeHtml(config.organizationName)}" style="display:block;width:${config.logoWidth}px;height:${config.logoHeight}px;border:0;" />` : '';
  const logoContent = logoImage && config.website ? `<a href="${escapeHtml(validateUrl(config.website))}" style="text-decoration:none;">${logoImage}</a>` : logoImage;
  const logo = logoContent ? `<tr><td style="padding:8.25pt 0 0 0;">${logoContent}</td></tr>` : '';
  const values: Record<string, string> = {
    greeting: escapeHtml(config.defaultGreeting), name, role, contacts, avatar, logo,
    fontFamily: font, greetingSizePt: String(typography.greetingSizePt), nameSizePt: String(typography.nameSizePt),
    greetingLineHeightPt: lineHeightPt(typography.greetingSizePt), nameLineHeightPt: lineHeightPt(typography.nameSizePt),
    textColor: typography.textColor, secondaryTextColor: typography.secondaryTextColor
  };
  // Use a callback so replacement data containing `$&` or `$'` stays literal.
  const placeholders = [...htmlTemplate.matchAll(/{{([^{}]*)}}/g)];
  if (placeholders.some(([, key]) => !key || !(key in values)) || /{{|}}/.test(htmlTemplate.replace(/{{[^{}]*}}/g, ''))) throw new Error('Signature template contains an unsupported placeholder.');
  const rendered = htmlTemplate.replace(/{{([A-Za-z][A-Za-z0-9]*)}}/g, (placeholder, key: string) => values[key] ?? placeholder);
  if (rendered.length > MAX_HTML) throw new Error('Generated signature exceeds 30,000 characters.');
  return rendered;
}
