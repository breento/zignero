import template from './template.html?raw';
import type { OrganizationConfig, UserProfile } from './types';
import { validateUrl } from './config';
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
export function renderSignature(profile: UserProfile, config: OrganizationConfig, htmlTemplate = template): string {
  if (htmlTemplate.length > MAX_HTML) throw new Error('Signature template is too large.');
  const name = escapeHtml(profile.displayName || 'Your name');
  const roleText = [profile.jobTitle, profile.department].filter((value): value is string => Boolean(value)).map(escapeHtml).join(' · ');
  const role = roleText ? `<div style="margin-top:2px;color:#52666e;">${roleText}</div>` : '';
  const address = [profile.officeLocation, profile.streetAddress, profile.postalCode, profile.city].filter(Boolean).join(', ') || config.defaultAddress;
  const contactValues = [profile.email && `<a href="mailto:${escapeHtml(profile.email)}" style="color:#176b68;text-decoration:none;">${escapeHtml(profile.email)}</a>`,
    profile.businessPhones?.[0] && escapeHtml(profile.businessPhones[0]), profile.mobilePhone && escapeHtml(profile.mobilePhone),
    address && escapeHtml(address)].filter(Boolean) as string[];
  const contacts = contactValues.map((value) => `<div style="margin-top:3px;"><span style="color:${config.primaryColor};font-weight:bold;">&#8226;</span>&nbsp;${value}</div>`).join('');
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
