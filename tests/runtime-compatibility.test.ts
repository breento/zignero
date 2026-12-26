import { afterEach, describe, expect, it, vi } from 'vitest';
import { encodeJpeg } from '@jimp/jpeg-js';
import UPNG from '@upng/upng-js/dist/UPNG.esm.js';
import { decodeBase64, encodeBase64 } from '../src/signature/base64';
import { defaultConfig } from '../src/signature/config';
import { renderSignature } from '../src/signature/engine';
import { contactIconDataUri } from '../src/signature/icons';
import { prepareSignatureAssets, resolveImageUrl } from '../src/signature/images';
import { resolvePublicAssetBase, resolvePublicAssetUrl } from '../src/runtime/public-url';

const { createNestablePublicClientApplication } = vi.hoisted(() => ({ createNestablePublicClientApplication: vi.fn() }));
function jpegFixture(width = 96, height = 96): Uint8Array {
  const pixels = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) {
    const offset = (y * width + x) * 4;
    pixels[offset] = (x * 3) & 255;
    pixels[offset + 1] = (y * 3) & 255;
    pixels[offset + 2] = ((x + y) * 2) & 255;
    pixels[offset + 3] = 255;
  }
  return encodeJpeg({ width, height, data: pixels }, { quality: 84 });
}
vi.mock('@azure/msal-browser', () => ({ createNestablePublicClientApplication }));

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('static runtime URL and Base64 helpers', () => {
  it('resolves Oracle config and asset URLs from build-time values without browser globals', () => {
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('document', undefined);
    const base = resolvePublicAssetBase('/zignero/', 'https://static.onbreento.nl');
    expect(base).toBe('https://static.onbreento.nl/zignero/');
    expect(resolvePublicAssetUrl('config.json', '/zignero/', 'https://static.onbreento.nl'))
      .toBe('https://static.onbreento.nl/zignero/config.json');
    expect(() => resolvePublicAssetUrl('https://other.example/config.json', '/zignero/', 'https://static.onbreento.nl')).toThrow(/outside the add-in origin/);
    expect(() => resolvePublicAssetBase('/zignero/', 'javascript:alert(1)')).toThrow(/origin is invalid/);
    expect(resolveImageUrl('/assets/logo.png', 'https://localhost:3001/'))
      .toBe('https://localhost:3001/assets/logo.png');
    expect(resolveImageUrl('/zignero/assets/logo.png', 'https://static.onbreento.nl/zignero/'))
      .toBe('https://static.onbreento.nl/zignero/assets/logo.png');
    expect(resolveImageUrl('assets/logo.png', 'https://static.onbreento.nl/zignero/'))
      .toBe('https://static.onbreento.nl/zignero/assets/logo.png');
    expect(resolveImageUrl('https://static.onbreento.nl/zignero/assets/logo.png', 'https://static.onbreento.nl/zignero/'))
      .toBe('https://static.onbreento.nl/zignero/assets/logo.png');
    expect(resolveImageUrl('/zignero/assets/logo.png', 'https://static.onbreento.nl/zignero/'))
      .not.toMatch(/logo\.png\/$/);
  });

  it('encodes and decodes bytes without atob, btoa, or Buffer', () => {
    vi.stubGlobal('atob', undefined);
    vi.stubGlobal('btoa', undefined);
    const bytes = new Uint8Array([0, 1, 2, 253, 254, 255]);
    expect(encodeBase64(bytes)).toBe('AAEC/f7/');
    expect([...decodeBase64(encodeBase64(bytes))]).toEqual([...bytes]);
    expect([...decodeBase64('AQI')]).toEqual([1, 2]);
    expect(() => decodeBase64('bad!')).toThrow(/Base64/);
  });
});

describe('signature assets without a browser renderer', () => {
  it('classifies invalid logo content types and unavailable arrayBuffer independently', async () => {
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    const config = { ...defaultConfig, logo: '/zignero/assets/logo.png' };
    const profile = { displayName: 'Alex' };

    const fetchMock = vi.fn().mockResolvedValue({ ok: true, headers: { get: (name: string) => name === 'content-type' ? 'text/html' : null } });
    vi.stubGlobal('fetch', fetchMock);
    const steps: unknown[] = [];
    const invalidType = await prepareSignatureAssets(profile, config, { assetBaseUrl: 'https://static.onbreento.nl/zignero/', onLogoStep: (...args) => steps.push(args) });
    expect(invalidType.logoIssue).toBe('logo-content-type-invalid');

    vi.stubGlobal('fetch', vi.fn().mockResolvedValue({ ok: true, headers: { get: (name: string) => name === 'content-type' ? 'image/png' : null } }));
    const noArrayBuffer = await prepareSignatureAssets(profile, config, { assetBaseUrl: 'https://static.onbreento.nl/zignero/' });
    expect(noArrayBuffer.logoIssue).toBe('logo-arraybuffer-unavailable');
  });

  it('continues without browser globals, embeds the PNG logo and contact icons, and omits only the avatar when requested', async () => {
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('Image', undefined);
    vi.stubGlobal('FileReader', undefined);
    vi.stubGlobal('TextDecoder', undefined);
    vi.stubGlobal('TextEncoder', undefined);

    const logoBytes = decodeBase64(contactIconDataUri('website').split(',')[1]);
    const arrayBuffer = Uint8Array.from(logoBytes).buffer as ArrayBuffer;
    const fetchMock = vi.fn().mockResolvedValue({
      ok: true,
      headers: { get: () => 'image/png' },
      arrayBuffer: async () => arrayBuffer
    });
    vi.stubGlobal('fetch', fetchMock);

    const config = { ...defaultConfig, logo: '/zignero/assets/logo.png' };
    const prepared = await prepareSignatureAssets({
      displayName: 'Alex Morgan', jobTitle: 'Engineer', department: 'Operations',
      email: 'alex@example.test', photoDataUrl: 'data:image/jpeg;base64,AA=='
    }, config, { assetBaseUrl: 'https://static.onbreento.nl/zignero/', includePhoto: false });

    expect(fetchMock).toHaveBeenCalledWith('https://static.onbreento.nl/zignero/assets/logo.png', { credentials: 'same-origin' });
    expect(prepared.profile.photoDataUrl).toBeUndefined();
    const html = renderSignature(prepared.profile, prepared.config);
    expect(html).toContain('Alex Morgan');
    expect(html).toContain('Engineer · Operations');
    expect(html).toContain('data:image/png;base64,');
    expect(html).not.toContain('Profile photo');
    expect((html.match(/data:image\/png;base64,/g) ?? []).length).toBe(4);
    expect(html.length).toBeLessThanOrEqual(30_000);
  });

  it('uses the same browser-independent avatar output for binary, data-URI, and fetched preview inputs', async () => {
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('Image', undefined);
    vi.stubGlobal('FileReader', undefined);
    vi.stubGlobal('TextDecoder', undefined);
    vi.stubGlobal('TextEncoder', undefined);
    const bytes = jpegFixture();
    const dataUri = `data:image/jpeg;base64,${encodeBase64(bytes)}`;
    const logo = contactIconDataUri('website');
    const config = { ...defaultConfig, logo };
    const binary = await prepareSignatureAssets({ displayName: 'Alex', photoBytes: bytes, photoMimeType: 'image/jpeg' }, config);
    const uri = await prepareSignatureAssets({ displayName: 'Alex', photoDataUrl: dataUri }, config);
    vi.stubGlobal('window', { location: { href: 'https://localhost:3001/' } });
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({}) }) });
    vi.stubGlobal('Image', function ImageStub() {});
    const browser = await prepareSignatureAssets({ displayName: 'Alex', photoBytes: bytes, photoMimeType: 'image/jpeg' }, config);

    vi.stubGlobal('window', undefined);
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('Image', undefined);
    vi.stubGlobal('fetch', vi.fn(async (input: RequestInfo | URL) => {
      expect(String(input)).toBe('https://static.onbreento.nl/zignero/assets/avatar.jpg');
      return { ok: true, headers: { get: (name: string) => name === 'content-type' ? 'image/jpeg' : String(bytes.length) }, arrayBuffer: async () => bytes.buffer as ArrayBuffer } as unknown as Response;
    }));
    const fetched = await prepareSignatureAssets({ displayName: 'Alex', photoDataUrl: '/zignero/assets/avatar.jpg' }, config, { assetBaseUrl: 'https://static.onbreento.nl/zignero/' });

    expect(binary.profile.photoDataUrl).toBe(uri.profile.photoDataUrl);
    expect(binary.profile.photoDataUrl).toBe(fetched.profile.photoDataUrl);
    expect(binary.profile.photoDataUrl).toBe(browser.profile.photoDataUrl);
    expect(binary.profile.photoDataUrl).toMatch(/^data:image\/png;base64,/);
    expect(renderSignature(binary.profile, binary.config)).toContain('alt="Profile photo"');
    expect(renderSignature(uri.profile, uri.config)).toContain('alt="Profile photo"');
    expect(renderSignature(fetched.profile, fetched.config)).toContain('alt="Profile photo"');
    expect(fetched.photoIssue).toBeUndefined();
  });

  it('passes validated PNG logos through byte-for-byte and rejects a bad PNG CRC', async () => {
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('Image', undefined);
    vi.stubGlobal('TextDecoder', undefined);
    vi.stubGlobal('TextEncoder', undefined);
    const logo = contactIconDataUri('website');
    const original = decodeBase64(logo.split(',')[1]);
    const valid = await prepareSignatureAssets({ displayName: 'Alex' }, { ...defaultConfig, logo });
    expect(valid.config.logo).toBe(logo);
    expect(valid.logoIssue).toBeUndefined();

    const corrupt = original.slice();
    corrupt[29] ^= 1;
    const invalid = await prepareSignatureAssets({ displayName: 'Alex' }, { ...defaultConfig, logo: `data:image/png;base64,${encodeBase64(corrupt)}` });
    expect(invalid.logoIssue).toBe('logo-png-invalid');
    expect(invalid.config.logo).toBe('');
    expect(invalid.signatureHtml).not.toContain('alt="Northstar Studio"');
  });

  it('converts JPEG logos with the shared codecs while preserving source dimensions', async () => {
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('Image', undefined);
    vi.stubGlobal('FileReader', undefined);
    vi.stubGlobal('TextDecoder', undefined);
    vi.stubGlobal('TextEncoder', undefined);
    const source = jpegFixture(80, 40);
    const logo = `data:image/jpeg;base64,${encodeBase64(source)}`;
    const prepared = await prepareSignatureAssets({ displayName: 'Alex' }, { ...defaultConfig, logo });
    expect(prepared.logoIssue).toBeUndefined();
    expect(prepared.config.logo).toMatch(/^data:image\/png;base64,/);
    const png = decodeBase64(prepared.config.logo!.split(',')[1]);
    const decoded = UPNG.decode(Uint8Array.from(png).buffer as ArrayBuffer);
    expect([decoded.width, decoded.height]).toEqual([80, 40]);

    vi.stubGlobal('fetch', vi.fn(async (input: RequestInfo | URL) => {
      expect(String(input)).toBe('https://static.onbreento.nl/zignero/assets/logo.jpg');
      return { ok: true, headers: { get: (name: string) => name === 'content-type' ? 'image/jpeg' : String(source.length) }, arrayBuffer: async () => Uint8Array.from(source).buffer } as unknown as Response;
    }));
    const fetched = await prepareSignatureAssets({ displayName: 'Alex' }, { ...defaultConfig, logo: '/zignero/assets/logo.jpg' }, { assetBaseUrl: 'https://static.onbreento.nl/zignero/' });
    expect(fetched.config.logo).toBe(prepared.config.logo);

    const tooWide = source.slice();
    const frame = tooWide.findIndex((byte, index) => byte === 0xff && [0xc0, 0xc1, 0xc2, 0xc3].includes(tooWide[index + 1]));
    expect(frame).toBeGreaterThanOrEqual(0);
    tooWide[frame + 7] = 0x10; tooWide[frame + 8] = 0x01;
    const oversized = await prepareSignatureAssets({ displayName: 'Alex' }, { ...defaultConfig, logo: `data:image/jpeg;base64,${encodeBase64(tooWide)}` });
    expect(oversized.logoIssue).toBe('logo-size-exceeded');
    expect(oversized.config.logo).toBe('');
  });

  it.each(['image/webp', 'image/gif'])('retains browser conversion for %s and uses the logoless fallback without browser APIs', async (mimeType) => {
    const png = contactIconDataUri('website');
    class ImageStub {
      naturalWidth = 40;
      naturalHeight = 20;
      onload: (() => void) | null = null;
      onerror: (() => void) | null = null;
      set src(_value: string) { this.onload?.(); }
    }
    const canvas = { width: 0, height: 0, getContext: () => ({ drawImage: vi.fn() }), toDataURL: () => png };
    vi.stubGlobal('window', { location: { href: 'https://localhost:3001/' } });
    vi.stubGlobal('document', { createElement: () => canvas });
    vi.stubGlobal('Image', ImageStub);
    vi.stubGlobal('fetch', vi.fn(async () => ({
      ok: true,
      headers: { get: (name: string) => name === 'content-type' ? mimeType : '3' },
      arrayBuffer: async () => Uint8Array.of(1, 2, 3).buffer
    }) as unknown as Response));
    const source = mimeType === 'image/webp' ? '/assets/logo.webp' : '/assets/logo.gif';
    const browser = await prepareSignatureAssets({ displayName: 'Alex' }, { ...defaultConfig, logo: source }, { assetBaseUrl: 'https://localhost:3001/' });
    expect(browser.config.logo).toBe(png);

    vi.stubGlobal('window', undefined);
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('Image', undefined);
    const classic = await prepareSignatureAssets({ displayName: 'Alex' }, { ...defaultConfig, logo: source }, { assetBaseUrl: 'https://localhost:3001/' });
    expect(classic.logoIssue).toBe('logo-processing-unavailable');
    expect(classic.config.logo).toBe('');
    expect(classic.signatureHtml).not.toContain('alt="Northstar Studio"');
  });
});

describe('production event runtime without browser globals', () => {
  it('in diagnostic builds inserts a privacy-safe status signature for a silent early failure', async () => {
    vi.resetModules();
    vi.stubEnv('VITE_EVENT_DIAGNOSTICS', 'true');
    vi.stubEnv('VITE_PUBLIC_ORIGIN', 'https://static.onbreento.nl');
    vi.stubEnv('BASE_URL', '/zignero/');
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    const inserted: string[] = [];
    vi.stubGlobal('Office', {
      actions: { associate: vi.fn() }, onReady: () => Promise.resolve(),
      context: { requirements: { isSetSupported: (name: string) => name === 'Mailbox' }, mailbox: { item: {
        itemType: 'message',
        getComposeTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: { composeType: 'newMail' } }),
        body: { getTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: 'html' }),
          setSignatureAsync: (html: string, _options: unknown, callback: (result: unknown) => void) => { inserted.push(html); callback({ status: 'succeeded' }); } }
      } } },
      MailboxEnums: { ItemType: { Message: 'message' } }, CoercionType: { Html: 'html' }, AsyncResultStatus: { Succeeded: 'succeeded' }
    });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue({ ok: true, json: async () => ({ ...defaultConfig, debug: true, insertion: { ...defaultConfig.insertion, automatic: true } }) }));
    const event = { completed: vi.fn() };
    const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');
    await onNewMessageComposeHandler(event);
    expect(inserted).toHaveLength(1);
    expect(inserted[0]).toContain('Zignero – Production diagnostic');
    expect(inserted[0]).toContain('Last successful stage: Compose type accepted');
    expect(inserted[0]).toContain('Failure stage: NestedAppAuth available');
    expect(inserted[0]).toContain('Error category: nested-app-auth-unavailable');
    expect(inserted[0]).not.toContain('token');
    expect(event.completed).toHaveBeenCalledTimes(1);
  });

  it('identifies a logo HTTP failure and inserts the normal signature without a logo', async () => {
    vi.resetModules();
    vi.stubEnv('VITE_EVENT_DIAGNOSTICS', 'true');
    vi.stubEnv('VITE_ENTRA_CLIENT_ID', '11111111-1111-1111-1111-111111111111');
    vi.stubEnv('VITE_ENTRA_TENANT_ID', '22222222-2222-2222-2222-222222222222');
    vi.stubEnv('VITE_NAA_REDIRECT_URI', 'brk-multihub://static.onbreento.nl');
    vi.stubEnv('VITE_PUBLIC_ORIGIN', 'https://static.onbreento.nl');
    vi.stubEnv('BASE_URL', '/zignero/');
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    const inserted: string[] = [];
    vi.stubGlobal('Office', {
      actions: { associate: vi.fn() }, onReady: () => Promise.resolve(),
      context: { requirements: { isSetSupported: () => true }, mailbox: { item: {
        itemType: 'message', getComposeTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: { composeType: 'newMail' } }),
        body: { getTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: 'html' }),
          setSignatureAsync: (html: string, _options: unknown, callback: (result: unknown) => void) => { inserted.push(html); callback({ status: 'succeeded' }); } }
      } } },
      MailboxEnums: { ItemType: { Message: 'message' } }, CoercionType: { Html: 'html' }, AsyncResultStatus: { Succeeded: 'succeeded' }
    });
    vi.stubGlobal('fetch', vi.fn(async (input: RequestInfo | URL) => {
      const url = String(input);
      if (url.endsWith('/config.json')) return { ok: true, json: async () => ({ ...defaultConfig, debug: true, logo: '/zignero/assets/logo.png', insertion: { ...defaultConfig.insertion, automatic: true } }) } as Response;
      if (url.includes('/v1.0/me?')) return { ok: true, json: async () => ({ displayName: 'Alex Morgan', mail: 'alex@example.test' }) } as Response;
      if (url.endsWith('/assets/logo.png')) return { ok: false, status: 404, type: 'default', url: 'https://static.onbreento.nl/zignero/assets/logo.png?signature=do-not-show', redirected: false, headers: { get: () => 'text/html' } } as unknown as Response;
      throw new Error('Unexpected request in test.');
    }));
    createNestablePublicClientApplication.mockReset().mockResolvedValue({ getAllAccounts: () => [], acquireTokenSilent: async () => ({ accessToken: 'test-only-token' }) });

    const event = { completed: vi.fn() };
    const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');
    await onNewMessageComposeHandler(event);

    expect(inserted).toHaveLength(1);
    expect(inserted[0]).toContain('Zignero – Production diagnostic');
    expect(inserted[0]).toContain('Failure stage: Logo HTTP response validation');
    expect(inserted[0]).toContain('Error category: logo-http-error');
    expect(inserted[0]).toContain('HTTP status: 404 (number)');
    expect(inserted[0]).toContain('response.ok: false (boolean)');
    expect(inserted[0]).toContain('Response type: default');
    expect(inserted[0]).toContain('Raw config logo path: /zignero/assets/logo.png');
    expect(inserted[0]).toContain('Validated logo path: /zignero/assets/logo.png');
    expect(inserted[0]).toContain('Resolved logo URL: https://static.onbreento.nl/zignero/assets/logo.png');
    expect(inserted[0]).toContain('Response URL: https://static.onbreento.nl/zignero/assets/logo.png');
    expect(inserted[0]).toContain('Redirected: false');
    expect(inserted[0]).not.toContain('do-not-show');
    expect(inserted[0]).toContain('Alex Morgan');
    expect(inserted[0]).toContain('mailto:alex@example.test');
    expect(inserted[0]).not.toContain('alt="Northstar Studio"');
    expect(event.completed).toHaveBeenCalledTimes(1);
  });

  it('fetches and Base64-encodes the Graph avatar without FileReader when photo loading is requested', async () => {
    vi.resetModules();
    vi.stubEnv('VITE_ENTRA_CLIENT_ID', '11111111-1111-1111-1111-111111111111');
    vi.stubEnv('VITE_ENTRA_TENANT_ID', '22222222-2222-2222-2222-222222222222');
    vi.stubEnv('VITE_NAA_REDIRECT_URI', 'brk-multihub://localhost:3001');
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('FileReader', undefined);
    vi.stubGlobal('Office', { context: { requirements: { isSetSupported: () => true } } });
    const photoBytes = new Uint8Array([0xff, 0xd8, 0x01, 0x02, 0xff, 0xd9]);
    const photoBuffer = Uint8Array.from(photoBytes).buffer as ArrayBuffer;
    vi.stubGlobal('fetch', vi.fn(async (input: RequestInfo | URL) => String(input).includes('/photos/')
      ? { ok: true, headers: { get: () => 'image/jpeg' }, arrayBuffer: async () => photoBuffer } as unknown as Response
      : { ok: true, json: async () => ({ displayName: 'Alex' }) } as Response));
    createNestablePublicClientApplication.mockReset().mockResolvedValue({ getAllAccounts: () => [], acquireTokenSilent: async () => ({ accessToken: 'test-only-token' }) });

    const { fetchProfile } = await import('../src/auth/graph');
    const result = await fetchProfile({ allowInteraction: false });
    expect(result.profile.photoDataUrl).toBe(`data:image/jpeg;base64,${encodeBase64(photoBytes)}`);
    expect([...result.profile.photoBytes ?? []]).toEqual([...photoBytes]);
    expect(result.profile.photoMimeType).toBe('image/jpeg');
    expect(result.photoDiagnostic).toBe('available');
    const binaryOnly = await fetchProfile({ allowInteraction: false, includePhotoDataUrl: false });
    expect(binaryOnly.profile.photoDataUrl).toBeUndefined();
    expect([...binaryOnly.profile.photoBytes ?? []]).toEqual([...photoBytes]);
  });

  it('uses the build-time redirect and URLs, inserts a signature with a browser-independent avatar, and completes once', async () => {
    vi.resetModules();
    vi.stubEnv('VITE_EVENT_DIAGNOSTICS', 'true');
    vi.stubEnv('VITE_ENTRA_CLIENT_ID', '11111111-1111-1111-1111-111111111111');
    vi.stubEnv('VITE_ENTRA_TENANT_ID', '22222222-2222-2222-2222-222222222222');
    vi.stubEnv('VITE_NAA_REDIRECT_URI', 'brk-multihub://static.onbreento.nl');
    vi.stubEnv('VITE_PUBLIC_ORIGIN', 'https://static.onbreento.nl');
    vi.stubEnv('BASE_URL', '/zignero/');
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('Image', undefined);
    vi.stubGlobal('FileReader', undefined);
    vi.stubGlobal('TextDecoder', undefined);
    vi.stubGlobal('TextEncoder', undefined);

    const registered: Array<[string, (event: unknown) => void]> = [];
    const initOrder: string[] = [];
    const inserted: string[] = [];
    const office = {
      actions: { associate: (name: string, handler: (event: unknown) => void) => { initOrder.push('associate'); registered.push([name, handler]); } },
      onReady: () => { initOrder.push('onReady'); return Promise.resolve({ host: 'outlook' }); },
      context: {
        requirements: { isSetSupported: () => true },
        mailbox: { item: {
          itemType: 'message',
          getComposeTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: { composeType: 'newMail' } }),
          body: {
            getTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: 'html' }),
            setSignatureAsync: (html: string, _options: unknown, callback: (result: unknown) => void) => { inserted.push(html); callback({ status: 'succeeded' }); }
          }
        } }
      },
      MailboxEnums: { ItemType: { Message: 'message' } },
      CoercionType: { Html: 'html' },
      AsyncResultStatus: { Succeeded: 'succeeded' }
    };
    vi.stubGlobal('Office', office);
    const png = decodeBase64(contactIconDataUri('website').split(',')[1]);
    const logoBuffer = Uint8Array.from(png).buffer as ArrayBuffer;
    const photoPixels = new Uint8Array(96 * 96 * 4);
    for (let y = 0; y < 96; y++) for (let x = 0; x < 96; x++) {
      const offset = (y * 96 + x) * 4;
      photoPixels[offset] = (x * 3) & 255;
      photoPixels[offset + 1] = (y * 3) & 255;
      photoPixels[offset + 2] = ((x + y) * 2) & 255;
      photoPixels[offset + 3] = 255;
    }
    const photoBuffer = encodeJpeg({ width: 96, height: 96, data: photoPixels }, { quality: 84 }).buffer as ArrayBuffer;
    const requestUrls: string[] = [];
    vi.stubGlobal('fetch', vi.fn(async (input: RequestInfo | URL) => {
      const url = String(input);
      requestUrls.push(url);
      if (url.endsWith('/config.json')) return { ok: true, json: async () => ({ ...defaultConfig, debug: true, logo: '/zignero/assets/logo.png', insertion: { ...defaultConfig.insertion, automatic: true } }) } as Response;
      if (url.includes('/v1.0/me?')) return { ok: true, json: async () => ({ displayName: 'Alex Morgan', jobTitle: 'Engineer', department: 'Operations', mail: 'alex@example.test', businessPhones: ['+31 10 555 0180'] }) } as Response;
      if (url.includes('/photos/')) return { ok: true, headers: { get: () => 'image/jpeg' }, arrayBuffer: async () => photoBuffer } as unknown as Response;
      if (url.endsWith('/assets/logo.png')) return { ok: true, headers: { get: () => 'image/png' }, arrayBuffer: async () => logoBuffer } as unknown as Response;
      throw new Error('Unexpected request in test.');
    }));

    createNestablePublicClientApplication.mockReset().mockResolvedValue({
      getAllAccounts: () => [],
      acquireTokenSilent: async () => ({ accessToken: 'test-only-token' }),
      acquireTokenPopup: vi.fn()
    });
    const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');
    expect(initOrder).toEqual(['associate', 'onReady']);
    const event = { completed: vi.fn() };
    await onNewMessageComposeHandler(event);

    expect(createNestablePublicClientApplication).toHaveBeenCalledWith({ auth: expect.objectContaining({ redirectUri: 'brk-multihub://static.onbreento.nl' }) });
    expect(requestUrls).toContain('https://static.onbreento.nl/zignero/config.json');
    expect(requestUrls).toContain('https://static.onbreento.nl/zignero/assets/logo.png');
    expect(requestUrls.some((url) => url.includes('/photos/'))).toBe(true);
    expect(inserted).toHaveLength(1);
    expect(inserted[0]).toContain('Alex Morgan');
    expect(inserted[0]).toContain('Engineer · Operations');
    expect(inserted[0]).toContain('data:image/png;base64,');
    expect(inserted[0]).toContain('alt="Profile photo"');
    expect(inserted[0]).not.toContain('Zignero – Production diagnostic');
    expect(event.completed).toHaveBeenCalledTimes(1);
  });

  it('keeps the normal signature and shows only a generic stage when browser-independent avatar decoding fails', async () => {
    vi.resetModules();
    vi.stubEnv('VITE_EVENT_DIAGNOSTICS', 'true');
    vi.stubEnv('VITE_ENTRA_CLIENT_ID', '11111111-1111-1111-1111-111111111111');
    vi.stubEnv('VITE_ENTRA_TENANT_ID', '22222222-2222-2222-2222-222222222222');
    vi.stubEnv('VITE_NAA_REDIRECT_URI', 'brk-multihub://static.onbreento.nl');
    vi.stubEnv('VITE_PUBLIC_ORIGIN', 'https://static.onbreento.nl');
    vi.stubEnv('BASE_URL', '/zignero/');
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('Image', undefined);
    vi.stubGlobal('FileReader', undefined);
    const inserted: string[] = [];
    vi.stubGlobal('Office', {
      actions: { associate: vi.fn() }, onReady: () => Promise.resolve(),
      context: { requirements: { isSetSupported: () => true }, mailbox: { item: {
        itemType: 'message', getComposeTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: { composeType: 'newMail' } }),
        body: { getTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: 'html' }),
          setSignatureAsync: (html: string, _options: unknown, callback: (result: unknown) => void) => { inserted.push(html); callback({ status: 'succeeded' }); } }
      } } },
      MailboxEnums: { ItemType: { Message: 'message' } }, CoercionType: { Html: 'html' }, AsyncResultStatus: { Succeeded: 'succeeded' }
    });
    const validLogo = decodeBase64(contactIconDataUri('website').split(',')[1]);
    const logoBuffer = Uint8Array.from(validLogo).buffer as ArrayBuffer;
    vi.stubGlobal('fetch', vi.fn(async (input: RequestInfo | URL) => {
      const url = String(input);
      if (url.endsWith('/config.json')) return { ok: true, json: async () => ({ ...defaultConfig, debug: true, logo: '/zignero/assets/logo.png', insertion: { ...defaultConfig.insertion, automatic: true } }) } as Response;
      if (url.includes('/v1.0/me?')) return { ok: true, json: async () => ({ displayName: 'Alex Morgan', mail: 'alex@example.test' }) } as Response;
      if (url.includes('/photos/')) return { ok: true, headers: { get: () => 'image/jpeg' }, arrayBuffer: async () => Uint8Array.from([0xff, 0xd8, 1, 2, 0xff, 0xd9]).buffer as ArrayBuffer } as unknown as Response;
      if (url.endsWith('/assets/logo.png')) return { ok: true, headers: { get: () => 'image/png' }, arrayBuffer: async () => logoBuffer } as unknown as Response;
      throw new Error('Unexpected request in test.');
    }));
    createNestablePublicClientApplication.mockReset().mockResolvedValue({ getAllAccounts: () => [], acquireTokenSilent: async () => ({ accessToken: 'test-only-token' }) });
    const event = { completed: vi.fn() };
    const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');
    await onNewMessageComposeHandler(event);
    expect(inserted).toHaveLength(1);
    expect(inserted[0]).toContain('Last successful stage: Photo format validated');
    expect(inserted[0]).toContain('Failure stage: Photo decoded');
    expect(inserted[0]).toContain('Error category: image-decode-failed');
    expect(inserted[0]).toContain('Alex Morgan');
    expect(inserted[0]).not.toContain('alt="Profile photo"');
    expect(inserted[0]).not.toContain('data:image/jpeg;base64,');
    expect(inserted[0]).not.toContain('test-only-token');
    expect(event.completed).toHaveBeenCalledTimes(1);
  });

  it('completes once when the Graph request fails after silent authentication', async () => {
    vi.resetModules();
    vi.stubEnv('VITE_ENTRA_CLIENT_ID', '11111111-1111-1111-1111-111111111111');
    vi.stubEnv('VITE_ENTRA_TENANT_ID', '22222222-2222-2222-2222-222222222222');
    vi.stubEnv('VITE_NAA_REDIRECT_URI', 'brk-multihub://static.onbreento.nl');
    vi.stubEnv('VITE_PUBLIC_ORIGIN', 'https://static.onbreento.nl');
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('window', undefined);
    vi.stubGlobal('location', undefined);
    vi.stubGlobal('Office', { actions: { associate: vi.fn() }, onReady: () => Promise.resolve(), AsyncResultStatus: { Succeeded: 'succeeded' }, context: { requirements: { isSetSupported: () => true }, mailbox: { item: {
      getComposeTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: { composeType: 'newMail' } })
    } } } });
    vi.stubGlobal('fetch', vi.fn(async (input: RequestInfo | URL) => String(input).endsWith('/config.json')
      ? { ok: true, json: async () => ({ ...defaultConfig, insertion: { ...defaultConfig.insertion, automatic: true } }) } as Response
      : { ok: false } as Response));
    createNestablePublicClientApplication.mockReset().mockResolvedValue({ getAllAccounts: () => [], acquireTokenSilent: async () => ({ accessToken: 'test-only-token' }) });
    const warnings = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');
    const event = { completed: vi.fn() };
    await onNewMessageComposeHandler(event);
    expect(warnings).toHaveBeenCalledWith('[Zignero:event] Failure stage=Graph profile retrieved category=graph-request-failed');
    expect(event.completed).toHaveBeenCalledTimes(1);
  });
});
