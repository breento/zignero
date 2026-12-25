import { fetchProfile } from '../auth/graph';
import { validateConfig } from '../signature/config';
import { prepareSignatureAssets } from '../signature/images';
import { renderSignature } from '../signature/engine';
import { insertSignature } from './insert';

interface LaunchEvent { completed(): void }
type ComposeKind = 'newMail' | 'reply' | 'forward';
type EventStage = 'startup' | 'requirements' | 'browser-runtime' | 'configuration' | 'compose-type' | 'silent-authentication' | 'graph-profile' | 'signature-generation' | 'signature-insertion';

let debugEnabled = false;
function eventLog(message: string): void {
  if (debugEnabled) console.info(`[Zignero:event] ${message}`);
}
function eventStatus(message: string): void {
  console.info(`[Zignero:event] ${message}`);
}
function eventFailure(stage: string, category: string): void {
  console.warn(`[Zignero:event] Failure stage=${stage} category=${category}`);
}

export function isComposeTypeEnabled(kind: ComposeKind, insertion: { newMessages: boolean; replies: boolean; forwards: boolean }): boolean {
  return kind === 'newMail' ? insertion.newMessages : kind === 'reply' ? insertion.replies : insertion.forwards;
}

function composeType(): Promise<ComposeKind | undefined> {
  return new Promise((resolve) => {
    const item = Office.context.mailbox?.item;
    if (!item || typeof item.getComposeTypeAsync !== 'function') { resolve(undefined); return; }
    item.getComposeTypeAsync((result) => resolve(result.status === Office.AsyncResultStatus.Succeeded ? result.value.composeType as ComposeKind : undefined));
  });
}

export async function onNewMessageComposeHandler(event: LaunchEvent): Promise<void> {
  eventStatus('Compose event received');
  let stage: EventStage = 'startup';
  try {
    if (typeof Office === 'undefined') {
      eventFailure(stage, 'office-js-unavailable');
      return;
    }
    stage = 'requirements';
    if (!Office.context.requirements.isSetSupported('Mailbox', '1.10')) {
      eventFailure(stage, 'mailbox-requirement-unsupported');
      return;
    }
    stage = 'browser-runtime';
    // Circular PNG preparation needs the browser canvas available in Outlook's browser runtime.
    if (typeof window === 'undefined' || typeof document === 'undefined') {
      eventFailure(stage, 'browser-image-runtime-unavailable');
      return;
    }

    stage = 'configuration';
    const response = await fetch(new URL(`${import.meta.env.BASE_URL}config.json`, location.origin));
    if (!response.ok) {
      eventFailure(stage, 'configuration-request-failed');
      return;
    }
    let config;
    try { config = validateConfig(await response.json()); }
    catch { eventFailure(stage, 'configuration-invalid'); return; }
    debugEnabled = config.debug;
    eventLog('Configuration loaded');
    if (!config.insertion.automatic) {
      eventLog('Automatic insertion disabled');
      return;
    }

    stage = 'compose-type';
    const kind = await composeType();
    eventLog(`Compose type detected: ${kind ?? 'unavailable'}`);
    if (!kind) {
      eventFailure(stage, 'compose-type-unavailable');
      return;
    }
    if (!isComposeTypeEnabled(kind, config.insertion)) {
      eventLog('Automatic insertion disabled for compose type');
      return;
    }

    stage = 'silent-authentication';
    const graph = await fetchProfile({
      allowInteraction: false,
      onSilentAuth: (state) => eventLog(`Silent authentication ${state}`)
    });
    stage = 'graph-profile';
    eventLog('Graph profile retrieved');

    stage = 'signature-generation';
    const prepared = await prepareSignatureAssets(graph.profile, config);
    const html = renderSignature(prepared.profile, prepared.config);
    eventLog('Signature generated');

    stage = 'signature-insertion';
    await insertSignature(html);
    eventLog('Signature inserted');
  } catch {
    const category = stage === 'silent-authentication' ? 'silent-authentication-failed'
      : stage === 'graph-profile' ? 'graph-request-failed'
        : stage === 'signature-generation' ? 'signature-generation-failed'
          : stage === 'signature-insertion' ? 'signature-insertion-failed'
            : stage === 'configuration' ? 'configuration-request-failed' : 'unexpected-error';
    eventFailure(stage, category);
  } finally {
    try {
      event.completed();
      eventStatus('Event completed');
    } catch {
      eventFailure('event-completion', 'event-completion-failed');
    }
  }
}

eventStatus('Script loaded');
const officeAvailable = typeof Office !== 'undefined';
eventStatus(`Office.js available: ${officeAvailable}`);
if (officeAvailable && typeof Office.actions?.associate === 'function') {
  Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
  eventStatus('Event handler registered: onNewMessageComposeHandler');
  try {
    eventStatus('Office.onReady called');
    void Office.onReady().then(() => {
      eventStatus('Office.onReady completed');
    }).catch(() => {
      eventFailure('initialization', 'office-on-ready-failed');
    });
  } catch {
    eventFailure('initialization', 'office-on-ready-failed');
  }
} else {
  eventFailure('registration', 'office-actions-unavailable');
}
