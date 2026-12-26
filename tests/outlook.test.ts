import { afterEach, describe, expect, it, vi } from 'vitest';
import { insertSignature } from '../src/outlook/insert';
import { defaultConfig } from '../src/signature/config';

afterEach(() => { vi.unstubAllGlobals(); vi.restoreAllMocks(); });

describe('manual signature insertion', () => {
  it('uses setSignatureAsync for HTML and does not replace the message body', async () => {
    const calls: unknown[][] = [];
    const body = {
      getTypeAsync: (callback: (result: unknown) => void) => callback({ status: 'succeeded', value: 'html' }),
      setSignatureAsync: (...args: unknown[]) => { calls.push(args); (args[2] as (result: unknown) => void)({ status: 'succeeded' }); }
    };
    vi.stubGlobal('Office', {
      context: { requirements: { isSetSupported: () => true }, mailbox: { item: { itemType: 'message', body } } },
      MailboxEnums: { ItemType: { Message: 'message' } }, CoercionType: { Html: 'html' },
      AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' }
    });
    await insertSignature('<p>signature</p>');
    expect(calls).toHaveLength(1);
    expect(calls[0][0]).toBe('<p>signature</p>');
    expect(calls[0][1]).toEqual({ coercionType: 'html' });
  });
});

describe('automatic insertion configuration and event completion', () => {
  it('is opt-in and independently gates new, reply, and forward compose types', async () => {
    vi.stubGlobal('Office', { actions: { associate: vi.fn() }, onReady: vi.fn().mockResolvedValue({ host: 'outlook' }) });
    const { isComposeTypeEnabled } = await import('../src/outlook/launch-event');
    expect(defaultConfig.insertion.automatic).toBe(false);
    expect(isComposeTypeEnabled('newMail', { newMessages: true, replies: false, forwards: false })).toBe(true);
    expect(isComposeTypeEnabled('reply', { newMessages: true, replies: false, forwards: true })).toBe(false);
    expect(isComposeTypeEnabled('forward', { newMessages: true, replies: true, forwards: true })).toBe(true);
  });

  it('completes the event when automatic insertion is disabled or configuration loading fails', async () => {
    vi.stubEnv('VITE_PUBLIC_ORIGIN', 'https://localhost:3001');
    vi.stubGlobal('Office', { actions: { associate: vi.fn() }, onReady: vi.fn().mockResolvedValue({ host: 'outlook' }), context: { requirements: { isSetSupported: () => true } } });
    vi.stubGlobal('location', { origin: 'https://localhost:3001' });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue({ ok: true, json: async () => defaultConfig }));
    const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');
    const event = { completed: vi.fn() };
    await onNewMessageComposeHandler(event);
    expect(event.completed).toHaveBeenCalledTimes(1);

    vi.stubGlobal('window', {});
    vi.stubGlobal('document', {});
    const warnings = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    vi.stubGlobal('fetch', vi.fn().mockRejectedValue(new Error('offline')));
    await onNewMessageComposeHandler(event);
    expect(event.completed).toHaveBeenCalledTimes(2);
    expect(warnings).toHaveBeenCalledWith('[Zignero:event] Failure stage=Configuration loaded category=configuration-request-failed');
  });

  it('logs startup and event milestones without configuration or profile values', async () => {
    vi.resetModules();
    vi.stubGlobal('Office', { actions: { associate: vi.fn() }, onReady: vi.fn().mockResolvedValue({ host: 'outlook' }) });
    const info = vi.spyOn(console, 'info').mockImplementation(() => undefined);
    const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');
    expect(info).toHaveBeenCalledWith('[Zignero:event] Script loaded');
    expect(info).toHaveBeenCalledWith('[Zignero:event] Office.js available: true');
    expect(info).toHaveBeenCalledWith('[Zignero:event] Event handler registered: onNewMessageComposeHandler');
    expect(info).toHaveBeenCalledWith('[Zignero:event] Office.onReady called');
    await Promise.resolve();
    expect(info).toHaveBeenCalledWith('[Zignero:event] Office.onReady completed');
    const event = { completed: vi.fn() };
    await onNewMessageComposeHandler(event);
    expect(info).toHaveBeenCalledWith('[Zignero:event] Compose event received');
    expect(info).toHaveBeenCalledWith('[Zignero:event] Event completed');
  });
});

describe('event runtime initialization', () => {
  it('associates the handler synchronously before requesting Office readiness', async () => {
    vi.resetModules();
    const calls: string[] = [];
    const associate = vi.fn(() => { calls.push('associate'); });
    const onReady = vi.fn(() => { calls.push('onReady'); return Promise.resolve({ host: 'outlook' }); });
    vi.stubGlobal('Office', { actions: { associate }, onReady });
    const info = vi.spyOn(console, 'info').mockImplementation(() => undefined);

    await import('../src/outlook/launch-event');

    expect(calls).toEqual(['associate', 'onReady']);
    expect(associate).toHaveBeenCalledWith('onNewMessageComposeHandler', expect.any(Function));
    await Promise.resolve();
    expect(info).toHaveBeenCalledWith('[Zignero:event] Office.onReady completed');
  });

  it('handles synchronous and asynchronous Office.onReady failures without preventing event completion', async () => {
    for (const onReady of [
      vi.fn(() => { throw new Error('private initialization detail'); }),
      vi.fn(() => Promise.reject(new Error('private initialization detail')))
    ]) {
      vi.resetModules();
      vi.stubGlobal('Office', {
        actions: { associate: vi.fn() },
        onReady,
        context: { requirements: { isSetSupported: () => false } }
      });
      const warnings = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
      const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');
      const event = { completed: vi.fn() };

      await onNewMessageComposeHandler(event);
      await Promise.resolve();

      expect(warnings).toHaveBeenCalledWith('[Zignero:event] Failure stage=initialization category=office-on-ready-failed');
      expect(event.completed).toHaveBeenCalledTimes(1);
      vi.restoreAllMocks();
    }
  });

  it('gates detailed event progress logs with the organization debug setting', async () => {
    for (const debug of [false, true]) {
      vi.resetModules();
      vi.stubEnv('VITE_PUBLIC_ORIGIN', 'https://localhost:3001');
      vi.stubGlobal('Office', {
        actions: { associate: vi.fn() },
        onReady: vi.fn().mockResolvedValue({ host: 'outlook' }),
        context: { requirements: { isSetSupported: () => true } }
      });
      vi.stubGlobal('window', {});
      vi.stubGlobal('document', {});
      vi.stubGlobal('location', { origin: 'https://localhost:3001' });
      vi.stubGlobal('fetch', vi.fn().mockResolvedValue({
        ok: true,
        json: async () => ({ ...defaultConfig, debug, insertion: { ...defaultConfig.insertion, automatic: false } })
      }));
      const info = vi.spyOn(console, 'info').mockImplementation(() => undefined);
      const { onNewMessageComposeHandler } = await import('../src/outlook/launch-event');

      await onNewMessageComposeHandler({ completed: vi.fn() });

      if (debug) {
        expect(info).toHaveBeenCalledWith('[Zignero:event] Configuration loaded');
        expect(info).toHaveBeenCalledWith('[Zignero:event] Automatic insertion disabled');
      } else {
        expect(info).not.toHaveBeenCalledWith('[Zignero:event] Configuration loaded');
        expect(info).not.toHaveBeenCalledWith('[Zignero:event] Automatic insertion disabled');
      }
      vi.restoreAllMocks();
    }
  });
});
