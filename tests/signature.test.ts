import { describe, expect, it } from 'vitest';
import { defaultConfig, validateConfig, validateUrl } from '../src/signature/config';
import { escapeHtml, renderSignature } from '../src/signature/engine';
import type { UserProfile } from '../src/signature/types';
const base: UserProfile = { displayName: 'A <B> & "C"', email: 'alex@example.test', jobTitle: 'Designer', department: 'Studio', mobilePhone: '+31 6 0000' };
describe('signature engine', () => {
  it('escapes user supplied HTML', () => { expect(escapeHtml(`<b>"x" & 'y'</b>`)).toBe('&lt;b&gt;&quot;x&quot; &amp; &#39;y&#39;&lt;/b&gt;'); });
  it('renders escaped values, optional details, and a template marker', () => {
    const html = renderSignature(base, defaultConfig);
    expect(html).toContain('A &lt;B&gt; &amp; &quot;C&quot;'); expect(html).toContain('Designer'); expect(html).toContain('alex@example.test');
    expect(html).toContain('data-zignero-signature="v1"'); expect(html).not.toContain('undefined');
  });
  it('omits empty optional fields and avatar', () => {
    const html = renderSignature({ displayName: 'Sam' }, defaultConfig);
    expect(html).toContain('>Sam<'); expect(html).not.toContain('alt="Profile photo"'); expect(html).toContain('Harbor Lane');
  });
  it('validates organization settings and dimensions', () => {
    expect(validateConfig(defaultConfig).contactStyle).toBe('icons');
    expect(validateConfig(defaultConfig).accentColor).toBe('#526E7B');
    expect(() => validateConfig({ ...defaultConfig, avatarWidth: 900 })).toThrow(/dimension/);
    expect(() => validateConfig({ ...defaultConfig, accentColor: 'red' })).toThrow(/color/);
    expect(() => validateConfig({ ...defaultConfig, contactStyle: 'emojis' })).toThrow(/contact style/);
  });
  it('allows HTTPS links and same-origin assets, rejects unsafe schemes', () => {
    expect(validateUrl('https://example.test/a')).toBe('https://example.test/a');
    expect(validateUrl('/assets/logo.png', true)).toBe('/assets/logo.png');
    expect(() => validateUrl('javascript:alert(1)')).toThrow();
    expect(() => validateUrl('//evil.test/a', true)).toThrow();
  });
  it('rejects oversized image data and HTML', () => {
    expect(() => renderSignature({ ...base, photoDataUrl: `data:image/png;base64,${'A'.repeat(260_000)}` }, defaultConfig)).toThrow(/Image data/);
    expect(() => renderSignature(base, defaultConfig, 'x'.repeat(30_001))).toThrow(/template/);
  });
  it('omits a missing photo and retains configured logo dimensions', () => {
    const html = renderSignature({ displayName: 'Taylor' }, { ...defaultConfig, logoWidth: 96, logoHeight: 28 });
    expect(html).not.toContain('Profile photo'); expect(html).toContain('width="96" height="28"');
  });
  it('defaults legacy configuration to icons and preserves primaryColor compatibility', () => {
    const { contactStyle: _style, accentColor: _accent, ...legacy } = defaultConfig;
    expect(validateConfig(legacy).contactStyle).toBe('icons');
    expect(validateConfig({ ...legacy, primaryColor: '#123456' }).accentColor).toBe('#123456');
  });
  it('renders the five ordered contact types in all supported styles', () => {
    const profile: UserProfile = { displayName: 'Pat', businessPhones: ['+31 10 555 0180'], mobilePhone: '+31 6 1234 5678', email: 'pat@example.test', streetAddress: '1 Main Street', postalCode: '3011 AA', city: 'Rotterdam' };
    const order = ['tel:+31105550180', 'tel:+31612345678', 'mailto:pat@example.test', 'href="https://northstar.example/"', '1 Main Street, 3011 AA Rotterdam'];
    for (const contactStyle of ['icons', 'bullets', 'none'] as const) {
      const html = renderSignature(profile, { ...defaultConfig, contactStyle });
      let previous = -1;
      for (const item of order) { const next = html.indexOf(item); expect(next).toBeGreaterThan(previous); previous = next; }
      expect(html).toContain('width="150" height="43"');
      if (contactStyle === 'icons') expect((html.match(/data:image\/png;base64,/g) ?? []).length).toBe(5);
      if (contactStyle === 'bullets') expect(html).toContain('&#8226;');
      if (contactStyle === 'none') expect(html).not.toContain('&#8226;');
    }
  });
  it('deduplicates phone numbers and creates valid tel and mailto links', () => {
    const html = renderSignature({ displayName: 'Pat', businessPhones: ['+31 10 555 0180', '+31 (10) 555-0180'], mobilePhone: '+31 10 555 0180', email: 'pat@example.test' }, { ...defaultConfig, contactStyle: 'none' });
    expect((html.match(/tel:\+31105550180/g) ?? []).length).toBe(1);
    expect(html).toContain('mailto:pat@example.test');
  });
  it('uses the organization address fallback and excludes office location and duplicate city', () => {
    const fallback = renderSignature({ displayName: 'Pat', officeLocation: 'Rotterdam Office' }, { ...defaultConfig, contactStyle: 'none' });
    expect(fallback).toContain('24 Harbor Lane, 3011 AA Rotterdam');
    expect(fallback).not.toContain('Rotterdam Office');
    const repeatedCity = renderSignature({ displayName: 'Pat', streetAddress: '1 Main Street, Rotterdam', postalCode: '3011 AA', city: 'Rotterdam' }, { ...defaultConfig, contactStyle: 'none' });
    expect(repeatedCity).toContain('1 Main Street, 3011 AA Rotterdam');
    expect(repeatedCity).not.toContain('Rotterdam, 3011 AA Rotterdam');
  });
  it('omits invalid contact data and uses the configured accent for bullets', () => {
    const html = renderSignature({ displayName: 'Pat', email: 'bad email', businessPhones: ['ext 5'] }, { ...defaultConfig, contactStyle: 'bullets', accentColor: '#123456' });
    expect(html).not.toContain('mailto:');
    expect(html).not.toContain('tel:');
    expect(html).toContain('color:#123456');
  });
});
