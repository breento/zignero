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
    expect(validateConfig(defaultConfig).organizationName).toBe(defaultConfig.organizationName);
    expect(() => validateConfig({ ...defaultConfig, avatarWidth: 900 })).toThrow(/dimension/);
    expect(() => validateConfig({ ...defaultConfig, primaryColor: 'red' })).toThrow(/color/);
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
});
