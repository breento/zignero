import { describe, expect, it } from 'vitest';
import { defaultConfig, validateConfig, validateUrl } from '../src/signature/config';
import { escapeHtml, renderSignature } from '../src/signature/engine';
import { contactIconDataUri } from '../src/signature/icons';
import { AVATAR_SIZE, centerCrop, dataUriToBlob, decodeImage, drawCircularAvatar, fitAvatarWithinSignatureBudget, resolveImageUrl } from '../src/signature/images';
import type { UserProfile } from '../src/signature/types';
const renderConfig = { ...defaultConfig, logo: contactIconDataUri('website') };
const base: UserProfile = { displayName: 'A <B> & "C"', email: 'alex@example.test', jobTitle: 'Designer', department: 'Studio', mobilePhone: '+31 6 0000' };
describe('signature engine', () => {
  it('escapes user supplied HTML', () => { expect(escapeHtml(`<b>"x" & 'y'</b>`)).toBe('&lt;b&gt;&quot;x&quot; &amp; &#39;y&#39;&lt;/b&gt;'); });
  it('renders escaped values, optional details, and a template marker', () => {
    const html = renderSignature(base, renderConfig);
    expect(html).toContain('A &lt;B&gt; &amp; &quot;C&quot;'); expect(html).toContain('Designer'); expect(html).toContain('alex@example.test');
    expect(html).toContain('data-zignero-signature="v1"'); expect(html).not.toContain('undefined');
  });
  it('omits empty optional fields and avatar', () => {
    const html = renderSignature({ displayName: 'Sam' }, renderConfig);
    expect(html).toContain('>Sam<'); expect(html).not.toContain('alt="Profile photo"'); expect(html).toContain('Harbor Lane');
  });
  it('validates organization settings and dimensions', () => {
    expect(validateConfig(defaultConfig).contactStyle).toBe('icons');
    expect(validateConfig(defaultConfig).accentColor).toBe('#526E7B');
    expect(() => validateConfig({ ...defaultConfig, avatarWidth: 900 })).toThrow(/dimension/);
    expect(() => validateConfig({ ...defaultConfig, accentColor: 'red' })).toThrow(/color/);
    expect(() => validateConfig({ ...defaultConfig, contactStyle: 'emojis' })).toThrow(/contact style/);
  });
  it('treats a missing or unsafe logo as optional while preserving the rest of the configuration', () => {
    expect(validateConfig({ ...defaultConfig, logo: undefined }).logo).toBeUndefined();
    expect(validateConfig({ ...defaultConfig, logo: 'javascript:alert(1)' }).logo).toBeUndefined();
    const config = validateConfig({ ...defaultConfig, logo: undefined });
    const html = renderSignature({ displayName: 'Pat', email: 'pat@example.test' }, config);
    expect(html).toContain('Pat');
    expect(html).toContain('mailto:pat@example.test');
    expect(html).not.toContain('alt="Northstar Studio"');
    expect(html).not.toContain('padding:8.25pt 0 0 0;');
  });
  it('keeps a valid root-relative Oracle logo path unchanged across repeated validation', () => {
    const raw = { ...defaultConfig, logo: '/zignero/assets/logo.png' };
    const once = validateConfig(raw);
    const twice = validateConfig(once);
    expect(once.logo).toBe('/zignero/assets/logo.png');
    expect(twice.logo).toBe('/zignero/assets/logo.png');
  });
  it('allows HTTPS links and same-origin assets, rejects unsafe schemes', () => {
    expect(validateUrl('https://example.test/a')).toBe('https://example.test/a');
    expect(validateUrl('/assets/logo.png', true)).toBe('/assets/logo.png');
    expect(() => validateUrl('javascript:alert(1)')).toThrow();
    expect(() => validateUrl('//evil.test/a', true)).toThrow();
    expect(() => validateUrl('/\\\\evil.test/logo.png', true)).toThrow();
    expect(() => validateUrl('https:\\evil.test/logo.png', true)).toThrow();
    expect(() => validateUrl('/%2f%2fevil.test/logo.png', true)).toThrow();
  });
  it('rejects oversized image data and HTML', () => {
    expect(() => renderSignature({ ...base, photoDataUrl: `data:image/png;base64,${'A'.repeat(260_000)}` }, renderConfig)).toThrow(/embedded PNG/);
    expect(() => renderSignature(base, defaultConfig, 'x'.repeat(30_001))).toThrow(/template/);
    expect(() => renderSignature({ displayName: 'x'.repeat(30_000) }, renderConfig)).toThrow(/30,000 characters/);
  });
  it('embeds logo and avatar PNGs and never emits local or relative image URLs', () => {
    const png = contactIconDataUri('website');
    const html = renderSignature({ displayName: 'Taylor', photoDataUrl: png }, { ...renderConfig, logo: png });
    expect(html).toMatch(/<img src=\"data:image\/png;base64,[^\"]+\"[^>]+alt=\"Profile photo\"/);
    expect(html).toMatch(/<img src=\"data:image\/png;base64,[^\"]+\"[^>]+alt=\"Northstar Studio\"/);
    expect(html).not.toMatch(/src=\"(?:https?:)?\/\//);
    expect(html).not.toContain('localhost');
    expect(() => renderSignature({ displayName: 'Taylor' }, defaultConfig)).toThrow(/embedded PNG/);
  });
  it('resolves same-origin image paths for fetching and rejects external hosting', () => {
    expect(resolveImageUrl('/assets/logo.png', 'https://localhost:3001/')).toBe('https://localhost:3001/assets/logo.png');
    expect(resolveImageUrl('data:image/png;base64,AA==', 'https://localhost:3001/')).toBe('data:image/png;base64,AA==');
    expect(() => resolveImageUrl('https://images.example/logo.png', 'https://localhost:3001/')).toThrow(/add-in origin/);
  });
  it('center-crops square, portrait, and landscape images without changing aspect ratio', () => {
    expect(centerCrop(96, 96)).toEqual({ sx: 0, sy: 0, sw: 96, sh: 96 });
    expect(centerCrop(80, 120)).toEqual({ sx: 0, sy: 20, sw: 80, sh: 80 });
    expect(centerCrop(160, 90)).toEqual({ sx: 35, sy: 0, sw: 90, sh: 90 });
    expect(() => centerCrop(0, 40)).toThrow(/invalid/);
  });
  it('draws a 4x supersampled circular crop and downsamples to 64 by 64', () => {
    const records: Array<{ width: number; height: number; arcs: unknown[][]; clipped: boolean; draws: unknown[][]; quality?: string }> = [];
    const makeCanvas = () => {
      const record = { width: 0, height: 0, arcs: [], clipped: false, draws: [] } as typeof records[number];
      const context = {
        imageSmoothingEnabled: false, set imageSmoothingQuality(value: 'low' | 'medium' | 'high') { record.quality = value; }, beginPath() {},
        arc(...args: unknown[]) { record.arcs.push(args); }, clip() { record.clipped = true; },
        drawImage(...args: unknown[]) { record.draws.push(args); }
      } as unknown as CanvasRenderingContext2D;
      const canvas = { get width() { return record.width; }, set width(v: number) { record.width = v; }, get height() { return record.height; }, set height(v: number) { record.height = v; }, getContext() { return context; } } as unknown as HTMLCanvasElement;
      records.push(record);
      return canvas;
    };
    const source = { naturalWidth: 160, naturalHeight: 90 } as HTMLImageElement;
    const result = drawCircularAvatar(source, source.naturalWidth, source.naturalHeight, makeCanvas);
    expect(AVATAR_SIZE).toBe(64);
    expect(records.map(({ width, height }) => [width, height])).toEqual([[256, 256], [64, 64]]);
    expect(records[0].arcs).toEqual([[128, 128, 128, 0, Math.PI * 2]]);
    expect(records[0].clipped).toBe(true);
    expect(records[0].quality).toBe('high'); expect(records[1].quality).toBe('high');
    expect(records[0].draws[0].slice(1)).toEqual([35, 0, 90, 90, 0, 0, 256, 256]);
    expect(records[1].draws[0].slice(1)).toEqual([0, 0, 256, 256, 0, 0, 64, 64]);
    expect(result.width).toBe(64);
  });
  it('classifies unavailable canvas contexts as image processing failures', () => {
    const unavailable = { getContext: () => null } as unknown as HTMLCanvasElement;
    expect(() => drawCircularAvatar({} as CanvasImageSource, 64, 64, () => unavailable)).toThrow(/canvas is unavailable/);
  });
  it('omits an avatar when it would exceed the signature budget and keeps the remaining signature', () => {
    const png = `data:image/png;base64,${'A'.repeat(28_000)}`;
    const fit = fitAvatarWithinSignatureBudget({ displayName: 'Pat', email: 'pat@example.test' }, renderConfig, png);
    expect(fit.included).toBe(false);
    expect(fit.issue).toBe('signature-size-exceeded');
    expect(fit.profile.photoDataUrl).toBeUndefined();
    expect(fit.html).toContain('mailto:pat@example.test');
    expect(fit.html).toContain('Northstar Studio');
    expect(fit.html.length).toBeLessThanOrEqual(30_000);
  });
  it('rejects invalid embedded image data and classifies decode failures', async () => {
    expect(() => dataUriToBlob('data:image/svg+xml;base64,PHN2Zz4=')).toThrow(/invalid/);
    expect(dataUriToBlob(contactIconDataUri('website')).type).toBe('image/png');
    const oldImageDescriptor = Object.getOwnPropertyDescriptor(globalThis, 'Image');
    class FailedImage {
      onload: (() => void) | null = null;
      onerror: (() => void) | null = null;
      set src(_value: string) { this.onerror?.(); }
    }
    Object.defineProperty(globalThis, 'Image', { configurable: true, writable: true, value: FailedImage });
    try { await expect(decodeImage('data:image/png;base64,AA==')).rejects.toThrow(/decoded/); }
    finally {
      if (oldImageDescriptor) Object.defineProperty(globalThis, 'Image', oldImageDescriptor);
      else Reflect.deleteProperty(globalThis, 'Image');
    }
  });
  it('omits a missing photo and retains configured logo dimensions', () => {
    const html = renderSignature({ displayName: 'Taylor' }, { ...renderConfig, logoWidth: 96, logoHeight: 28 });
    expect(html).not.toContain('Profile photo'); expect(html).toContain('width="96" height="28"');
  });
  it('defaults legacy configuration to icons and preserves primaryColor compatibility', () => {
    const { contactStyle: _style, accentColor: _accent, ...legacy } = defaultConfig;
    expect(validateConfig(legacy).contactStyle).toBe('icons');
    expect(validateConfig({ ...legacy, primaryColor: '#123456' }).accentColor).toBe('#123456');
  });
  it('uses backward-compatible typography and insertion defaults and validates overrides', () => {
    const { typography: _typography, insertion: _insertion, debug: _debug, ...legacy } = defaultConfig;
    expect(validateConfig(legacy).typography).toEqual(defaultConfig.typography);
    expect(validateConfig(legacy).insertion.automatic).toBe(false);
    expect(validateConfig(legacy).debug).toBe(false);
    expect(validateConfig({ ...legacy, typography: { ...defaultConfig.typography, fontFamily: 'Calibri', contactSizePt: 11 } }).typography.contactSizePt).toBe(11);
    expect(() => validateConfig({ ...legacy, typography: { ...defaultConfig.typography, fontFamily: 'Comic Sans' } })).toThrow(/font/);
    expect(() => validateConfig({ ...legacy, typography: { ...defaultConfig.typography, nameSizePt: 30 } })).toThrow(/size/);
    expect(() => validateConfig({ ...legacy, typography: { ...defaultConfig.typography, textColor: 'red' } })).toThrow(/color/);
    expect(() => validateConfig({ ...legacy, insertion: { automatic: 'yes' } })).toThrow(/insertion setting/);
  });
  it('renders configured typography and email-safe aligned contact rows', () => {
    const html = renderSignature({ displayName: 'Taylor $& $\'', jobTitle: 'Engineer', department: 'Infrastructure', email: 'taylor@example.test' }, { ...renderConfig, typography: { ...defaultConfig.typography, fontFamily: 'Calibri', greetingSizePt: 11, nameSizePt: 13, roleSizePt: 9, contactSizePt: 10 } });
    expect(html).toContain('font-family:Calibri, Arial, sans-serif');
    expect(html).toContain('font-size:11pt'); expect(html).toContain('font-size:13pt'); expect(html).toContain('font-size:9pt');
    expect(html).toContain('Engineer · Infrastructure');
    expect(html).toContain('width="18" valign="middle" style="width:18px;padding:0 4.5pt 2.25pt 0;vertical-align:middle;font-size:10pt;line-height:13.50pt;mso-line-height-rule:exactly;"');
    expect(html).toContain('valign="middle" style="padding:0 0 2.25pt 0;vertical-align:middle;font-size:10pt;line-height:13.50pt;mso-line-height-rule:exactly;"');
    expect(html).toContain('line-height:14.85pt;mso-line-height-rule:exactly');
    expect(html).toContain('line-height:17.55pt;mso-line-height-rule:exactly');
    expect(html).toContain('line-height:12.15pt;mso-line-height-rule:exactly');
    expect(html).toContain('overflow-wrap:anywhere');
    expect(html).toContain('Taylor $&amp; $&#39;');
    expect(renderSignature({ displayName: 'Name {{literal}}' }, renderConfig)).toContain('Name {{literal}}');
    expect(() => renderSignature({ displayName: 'Pat' }, renderConfig, '{{unknown}}')).toThrow(/placeholder/);
  });
  it('uses compact Word-friendly table spacing without fixed text-cell heights', () => {
    const html = renderSignature({ displayName: 'Taylor', jobTitle: 'Engineer', email: 'taylor@example.test' }, renderConfig);
    expect(html).toContain('padding:0 0 9pt 0;font-size:12pt;line-height:16.20pt;mso-line-height-rule:exactly');
    expect(html).toContain('padding:1.5pt 0 0 0;color:');
    expect(html).toContain('padding:6pt 0 0 0;');
    expect(html).toContain('padding:8.25pt 0 0 0;');
    expect(html).toContain('mso-table-lspace:0pt;mso-table-rspace:0pt');
    expect(html).not.toContain('margin:');
    expect(html).not.toMatch(/<(?:tr|td)\b[^>]*\bheight=/i);
    expect(html.match(/<td\b[^>]*>/gi)?.every((cell) => !/\bheight=|(?:^|;)\s*height:/i.test(cell))).toBe(true);
    expect(html.length).toBeLessThanOrEqual(30_000);
  });
  it('omits an optional website and validates mailto data without double escaping', () => {
    const config = { ...validateConfig({ ...defaultConfig, website: undefined }), logo: contactIconDataUri('website') };
    const html = renderSignature({ displayName: 'Pat', email: 'pat+tag@example.test' }, config);
    expect(html).toContain('mailto:pat%2Btag@example.test');
    expect(html).toContain('pat+tag@example.test');
    expect(html).not.toContain('northstar.example');
    expect(renderSignature({ displayName: 'Pat', email: 'bad <x>@example.test' }, config)).not.toContain('mailto:');
  });
  it('renders the five ordered contact types in all supported styles', () => {
    const profile: UserProfile = { displayName: 'Pat', businessPhones: ['+31 10 555 0180'], mobilePhone: '+31 6 1234 5678', email: 'pat@example.test', streetAddress: '1 Main Street', postalCode: '3011 AA', city: 'Rotterdam' };
    const order = ['tel:+31105550180', 'tel:+31612345678', 'mailto:pat@example.test', 'href="https://northstar.example/"', '1 Main Street, 3011 AA Rotterdam'];
    for (const contactStyle of ['icons', 'bullets', 'none'] as const) {
      const html = renderSignature(profile, { ...renderConfig, contactStyle });
      let previous = -1;
      for (const item of order) { const next = html.indexOf(item); expect(next).toBeGreaterThan(previous); previous = next; }
      expect(html).toContain('width="150" height="43"');
      if (contactStyle === 'icons') expect((html.match(/data:image\/png;base64,/g) ?? []).length).toBe(6);
      if (contactStyle === 'bullets') expect(html).toContain('&#8226;');
      if (contactStyle === 'none') expect(html).not.toContain('&#8226;');
    }
  });
  it('deduplicates phone numbers and creates valid tel and mailto links', () => {
    const html = renderSignature({ displayName: 'Pat', businessPhones: ['+31 10 555 0180', '+31 (10) 555-0180'], mobilePhone: '+31 10 555 0180', email: 'pat@example.test' }, { ...renderConfig, contactStyle: 'none' });
    expect((html.match(/tel:\+31105550180/g) ?? []).length).toBe(1);
    expect(html).toContain('mailto:pat@example.test');
  });
  it('uses the organization address fallback and excludes office location and duplicate city', () => {
    const fallback = renderSignature({ displayName: 'Pat', officeLocation: 'Rotterdam Office' }, { ...renderConfig, contactStyle: 'none' });
    expect(fallback).toContain('24 Harbor Lane, 3011 AA Rotterdam');
    expect(fallback).not.toContain('Rotterdam Office');
    const repeatedCity = renderSignature({ displayName: 'Pat', streetAddress: '1 Main Street, Rotterdam', postalCode: '3011 AA', city: 'Rotterdam' }, { ...renderConfig, contactStyle: 'none' });
    expect(repeatedCity).toContain('1 Main Street, 3011 AA Rotterdam');
    expect(repeatedCity).not.toContain('Rotterdam, 3011 AA Rotterdam');
  });
  it('omits invalid contact data and uses the configured accent for bullets', () => {
    const html = renderSignature({ displayName: 'Pat', email: 'bad email', businessPhones: ['ext 5'] }, { ...renderConfig, contactStyle: 'bullets', accentColor: '#123456' });
    expect(html).not.toContain('mailto:');
    expect(html).not.toContain('tel:');
    expect(html).toContain('color:#123456');
  });
});
