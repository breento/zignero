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
  if (src.startsWith('data:image/png;base64,')) {
    if (src.length > MAX_IMAGE_DATA || !/^data:image\/png;base64,[A-Za-z0-9+/]+={0,2}$/.test(src)) throw new Error('Image data is invalid or too large.');
    return src;
  }
  return validateUrl(src, true);
}
function cleanPhone(value: string): { display: string; href: string } | undefined {
  const display = value.trim();
  const digits = display.replace(/[\s().-]/g, '');
  if (!/^\+?\d{6,15}$/.test(digits)) return undefined;
  return { display, href: `tel:${digits}` };
}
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
    contacts.push({ icon, value: escapeHtml(phone.display), href: phone.href });
  };
  for (const phone of profile.businessPhones ?? []) addPhone(phone, 'businessPhone');
  addPhone(profile.mobilePhone, 'mobilePhone');
  if (profile.email && /^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(profile.email)) {
    const email = escapeHtml(profile.email.trim());
    contacts.push({ icon: 'email', value: email, href: `mailto:${email}` });
  }
  const website = validateUrl(config.website);
  contacts.push({ icon: 'website', value: escapeHtml(website.replace(/^https:\/\//i, '').replace(/\/$/, '')), href: website });
  const address = formatAddress(profile, config.defaultAddress);
  if (address) contacts.push({ icon: 'address', value: escapeHtml(address) });
  return contacts;
}
function renderContacts(profile: UserProfile, config: OrganizationConfig): string {
  const entries = contactsFor(profile, config);
  if (!entries.length) return '';
  const rows = entries.map(({ icon, value, href }) => {
    const symbol = config.contactStyle === 'icons'
      ? `<img src="${contactIconDataUri(icon)}" width="12" height="12" alt="" style="display:block;width:12px;height:12px;border:0;" />`
      : config.contactStyle === 'bullets' ? `<span style="color:${config.accentColor};font-size:13px;font-weight:bold;">&#8226;</span>` : '';
    const marker = symbol ? `<td width="18" style="width:18px;padding:0 6px 3px 0;vertical-align:top;">${symbol}</td>` : '';
    const text = href
      ? `<a href="${escapeHtml(href)}" style="color:${config.accentColor};text-decoration:none;word-break:break-all;">${value}</a>`
      : `<span style="word-break:break-all;">${value}</span>`;
    return `<tr>${marker}<td style="padding:0 0 3px 0;vertical-align:top;font-size:13px;line-height:18px;">${text}</td></tr>`;
  }).join('');
  return `<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin-top:7px;border-collapse:collapse;font-family:Arial,Helvetica,sans-serif;font-size:13px;line-height:18px;">${rows}</table>`;
}
export function renderSignature(profile: UserProfile, config: OrganizationConfig, htmlTemplate = template): string {
  if (htmlTemplate.length > MAX_HTML) throw new Error('Signature template is too large.');
  const name = escapeHtml(profile.displayName || 'Your name');
  const roleText = [profile.jobTitle, profile.department].filter((value): value is string => Boolean(value)).map(escapeHtml).join(' · ');
  const role = roleText ? `<div style="margin-top:2px;color:#52666e;font-size:13px;line-height:18px;">${roleText}</div>` : '';
  const contacts = renderContacts(profile, config);
  const avatar = profile.photoDataUrl ? `<td style="vertical-align:top;padding:1px 14px 0 0;"><img src="${imageSource(profile.photoDataUrl)}" width="${config.avatarWidth}" height="${config.avatarHeight}" alt="Profile photo" style="display:block;width:${config.avatarWidth}px;height:${config.avatarHeight}px;border:0;" /></td>` : '';
  const logo = `<a href="${escapeHtml(validateUrl(config.website))}" style="text-decoration:none;"><img src="${escapeHtml(imageSource(config.logo))}" width="${config.logoWidth}" height="${config.logoHeight}" alt="${escapeHtml(config.organizationName)}" style="display:block;width:${config.logoWidth}px;height:${config.logoHeight}px;border:0;" /></a>`;
  const rendered = htmlTemplate.replace('{{greeting}}', escapeHtml(config.defaultGreeting)).replace('{{name}}', name).replace('{{role}}', role)
    .replace('{{contacts}}', contacts).replace('{{avatar}}', avatar).replace('{{logo}}', logo);
  if (rendered.length > MAX_HTML) throw new Error('Generated signature exceeds 30,000 characters.');
  return rendered;
}
export function circularPngDataUrl(dataUrl: string): Promise<string> {
  return new Promise((resolve, reject) => {
    if (!dataUrl.startsWith('data:image/')) { reject(new Error('Profile photo is not an image.')); return; }
    const image = new Image(); image.onload = () => {
      const canvas = document.createElement('canvas'); canvas.width = 128; canvas.height = 128;
      const context = canvas.getContext('2d'); if (!context) { reject(new Error('Image processing is unavailable.')); return; }
      context.beginPath(); context.arc(64, 64, 64, 0, Math.PI * 2); context.clip();
      const scale = Math.max(128 / image.width, 128 / image.height); const w = image.width * scale; const h = image.height * scale;
      context.drawImage(image, (128 - w) / 2, (128 - h) / 2, w, h); resolve(canvas.toDataURL('image/png'));
    }; image.onerror = () => reject(new Error('Profile photo could not be processed.')); image.src = dataUrl;
  });
}
