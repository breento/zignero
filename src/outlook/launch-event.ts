import { fetchProfile, type GraphPhotoStage } from '../auth/graph';
import { validateConfig } from '../signature/config';
import { hasCanvasImageProcessing, prepareSignatureAssets, type LogoIssue, type LogoResponseDiagnostic, type LogoStage, type LogoUrlDiagnostic, type PhotoIssue } from '../signature/images';
import { processAvatarInput, type AvatarStage } from '../signature/avatar-pixels';
import { escapeHtml } from '../signature/engine';
import { resolvePublicAssetBase, resolvePublicAssetUrl } from '../runtime/public-url';
import { insertSignature } from './insert';

interface LaunchEvent { completed(): void }
type ComposeKind = 'newMail' | 'reply' | 'forward';
type EventStage = 'Compose event received' | 'Configuration loaded' | 'Automatic insertion enabled' | 'Compose type accepted' | 'NestedAppAuth available' | 'MSAL initialized' | 'Silent authentication' | 'Silent authentication successful' | 'Graph profile retrieved' | 'Graph photo requested' | 'Graph photo retrieved' | AvatarStage | LogoStage | 'Signature generated' | 'Signature inserted';
type FailureCategory = 'office-js-unavailable' | 'mailbox-requirement-unsupported' | 'public-origin-unavailable' | 'configuration-request-failed' | 'configuration-invalid' | 'automatic-insertion-disabled' | 'compose-type-unavailable' | 'compose-type-disabled' | 'nested-app-auth-unavailable' | 'msal-initialization-failed' | 'silent-authentication-failed' | 'graph-request-failed' | 'logo-processing-failed' | LogoIssue | PhotoIssue | 'image-encoding-failed' | 'avatar-processing-failed' | 'signature-generation-failed' | 'signature-insertion-failed' | 'event-timeout' | 'unexpected-error';

let debugEnabled = false;
const buildDiagnostics = import.meta.env.VITE_EVENT_DIAGNOSTICS === 'true';
function safeConsole(method: 'info' | 'warn', message: string): void {
  try { console[method](`[Zignero:event] ${message}`); } catch { /* Logging must never block event registration or completion. */ }
}
function eventLog(message: string): void {
  if (debugEnabled) safeConsole('info', message);
}
function eventStatus(message: string): void {
  safeConsole('info', message);
}
function eventFailure(stage: string, category: string): void {
  safeConsole('warn', `Failure stage=${stage} category=${category}`);
}

const EVENT_TIMEOUT_MS = 45_000;
const DIAGNOSTIC_INSERT_TIMEOUT_MS = 8_000;
function timeout<T>(promise: Promise<T>, delay: number): Promise<T> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('event-timeout')), delay);
    promise.then((value) => { clearTimeout(timer); resolve(value); }, (error) => { clearTimeout(timer); reject(error); });
  });
}
function diagnosticHtml(lastSuccessful: EventStage, failureStage: EventStage, category: FailureCategory, response?: LogoResponseDiagnostic, logoUrl?: LogoUrlDiagnostic): string {
  const responseDetails = response
    ? `<br />HTTP status: ${escapeHtml(response.statusValue)} (${escapeHtml(response.statusType)})<br />response.ok: ${escapeHtml(response.okValue)} (${escapeHtml(response.okType)})<br />Response type: ${escapeHtml(response.responseType)}`
    : '';
  const logoUrlDetails = logoUrl
    ? `<br />Raw config logo path: ${escapeHtml(logoUrl.configuredPath)}<br />Validated logo path: ${escapeHtml(logoUrl.validatedPath)}<br />Resolved logo URL: ${escapeHtml(logoUrl.resolvedUrl)}<br />Response URL: ${escapeHtml(logoUrl.responseUrl)}<br />Redirected: ${escapeHtml(logoUrl.redirected)}`
    : '';
  return `<div style="font-family:Arial,sans-serif;font-size:12pt;color:#26363D;"><strong>Zignero – Production diagnostic</strong><br />Last successful stage: ${escapeHtml(lastSuccessful)}<br />Failure stage: ${escapeHtml(failureStage)}<br />Error category: ${escapeHtml(category)}${responseDetails}${logoUrlDetails}</div>`;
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
  let stage: EventStage = 'Compose event received';
  let lastSuccessfulStage: EventStage = 'Compose event received';
  let failureCategory: FailureCategory | undefined;
  let cancelled = false;
  let regularInsertPending = false;
  let regularInserted = false;
  let completed = false;
  const finish = () => {
    if (completed) return;
    completed = true;
    try { event.completed(); eventStatus('Event completed'); }
    catch { eventFailure('Event completion', 'unexpected-error'); }
  };
  const diagnosticEnabled = () => buildDiagnostics;
  const run = async () => {
  try {
    if (typeof Office === 'undefined') {
      failureCategory = 'office-js-unavailable'; return;
    }
    stage = 'Compose event received';
    if (!Office.context.requirements.isSetSupported('Mailbox', '1.10')) {
      failureCategory = 'mailbox-requirement-unsupported'; return;
    }

    stage = 'Configuration loaded';
    const publicOrigin = import.meta.env.VITE_PUBLIC_ORIGIN as string | undefined;
    if (!publicOrigin) {
      failureCategory = 'public-origin-unavailable'; return;
    }
    const assetBaseUrl = resolvePublicAssetBase(import.meta.env.BASE_URL, publicOrigin);
    const response = await fetch(resolvePublicAssetUrl('config.json', import.meta.env.BASE_URL, publicOrigin));
    if (cancelled) return;
    if (!response.ok) {
      failureCategory = 'configuration-request-failed'; return;
    }
    let config;
    let configuredLogoPath: string | undefined;
    try {
      const rawConfig = await response.json() as Record<string, unknown>;
      if (typeof rawConfig.logo === 'string') configuredLogoPath = rawConfig.logo;
      config = validateConfig(rawConfig);
    }
    catch { failureCategory = 'configuration-invalid'; return; }
    debugEnabled = config.debug;
    lastSuccessfulStage = 'Configuration loaded';
    eventLog('Configuration loaded');
    if (!config.insertion.automatic) {
      eventLog('Automatic insertion disabled');
      stage = 'Automatic insertion enabled'; failureCategory = 'automatic-insertion-disabled'; return;
    }
    stage = 'Automatic insertion enabled'; lastSuccessfulStage = stage; eventLog(stage);

    stage = 'Compose type accepted';
    const kind = await composeType();
    if (cancelled) return;
    eventLog(`Compose type detected: ${kind ?? 'unavailable'}`);
    if (!kind) {
      failureCategory = 'compose-type-unavailable'; return;
    }
    if (!isComposeTypeEnabled(kind, config.insertion)) {
      eventLog('Automatic insertion disabled for compose type');
      failureCategory = 'compose-type-disabled'; return;
    }
    lastSuccessfulStage = stage; eventLog(stage);

    stage = 'NestedAppAuth available';
    const canvasAvailable = hasCanvasImageProcessing();
    const includePhoto = true;
    let failedGraphPhotoStage: GraphPhotoStage | undefined;
    let avatarLastSuccessfulStage: EventStage = 'Graph profile retrieved';
    if (!canvasAvailable) eventLog('Using browser-independent avatar processing because canvas image APIs are unavailable');
    const graph = await fetchProfile({
      allowInteraction: false,
      includePhoto,
      includePhotoDataUrl: canvasAvailable,
      onSilentAuth: (state) => {
        eventLog(`Silent authentication ${state}`);
        if (state === 'completed') { stage = 'Silent authentication successful'; lastSuccessfulStage = stage; eventLog(stage); }
        if (state === 'failed' && !failureCategory) { stage = 'Silent authentication'; failureCategory = 'silent-authentication-failed'; }
      },
      onRuntimeStage: (runtimeStage) => {
        eventLog(runtimeStage);
        if (runtimeStage === 'NestedAppAuth unavailable') { failureCategory = 'nested-app-auth-unavailable'; stage = 'NestedAppAuth available'; }
        if (runtimeStage === 'NestedAppAuth available' || runtimeStage === 'MSAL initialized') { stage = runtimeStage; lastSuccessfulStage = runtimeStage; }
        if (runtimeStage === 'MSAL initialization failed') { stage = 'MSAL initialized'; failureCategory = 'msal-initialization-failed'; }
      },
      onGraphRequestStarted: () => { stage = 'Graph profile retrieved'; },
      onProfileRetrieved: () => { stage = 'Graph profile retrieved'; lastSuccessfulStage = stage; eventLog(stage); },
      onPhotoStep: (photoStage, succeeded) => {
        stage = photoStage;
        if (!succeeded) failedGraphPhotoStage = photoStage;
        if (succeeded) { lastSuccessfulStage = photoStage; avatarLastSuccessfulStage = photoStage; }
        eventLog(`${photoStage}${succeeded ? ' completed' : ' started'}`);
      }
    });
    if (cancelled) return;
    stage = 'Graph profile retrieved';
    lastSuccessfulStage = stage;

    stage = 'Logo URL resolution';
    let activeLogoStage: LogoStage = 'Logo URL resolution';
    let failedLogoStage: LogoStage | undefined;
    let failedAvatarStage: AvatarStage | undefined;
    const prepared = await prepareSignatureAssets(graph.profile, config, {
      assetBaseUrl,
      includePhoto,
      avatarProcessor: canvasAvailable ? undefined : processAvatarInput,
      configuredLogoPath,
      onAvatarStep: (avatarStage, succeeded) => {
        stage = avatarStage;
        if (!succeeded) failedAvatarStage = avatarStage;
        if (succeeded) { lastSuccessfulStage = avatarStage; avatarLastSuccessfulStage = avatarStage; }
        eventLog(`${avatarStage}${succeeded ? ' completed' : ' started'}`);
      },
      onLogoStep: (logoStage, succeeded) => {
        activeLogoStage = logoStage;
        if (!succeeded) failedLogoStage = logoStage;
        stage = logoStage;
        if (succeeded) lastSuccessfulStage = logoStage;
        eventLog(`${logoStage}${succeeded ? ' completed' : ' started'}`);
      }
    });
    if (cancelled) return;
    const logoFailureStage = prepared.logoIssue ? failedLogoStage ?? activeLogoStage : undefined;
    if (prepared.logoIssue) eventFailure(logoFailureStage!, prepared.logoIssue);
    const graphPhotoIssue = graph.photoDiagnostic && graph.photoDiagnostic !== 'available' ? graph.photoDiagnostic : undefined;
    const avatarIssue = prepared.photoIssue ?? graphPhotoIssue;
    const avatarFailureStage: EventStage | undefined = avatarIssue
      ? failedAvatarStage ?? failedGraphPhotoStage ?? (prepared.photoIssue === 'signature-size-exceeded' ? 'Signature generated' : stage)
      : undefined;
    if (avatarIssue) eventFailure(avatarFailureStage!, avatarIssue);
    stage = 'Signature generated';
    let html = prepared.signatureHtml;
    if (prepared.logoIssue && buildDiagnostics) {
      html = `${diagnosticHtml(lastSuccessfulStage, logoFailureStage ?? stage, prepared.logoIssue, prepared.logoResponseDiagnostic, prepared.logoUrlDiagnostic)}${html}`;
      if (html.length > 30_000) throw new Error('Signature size limit exceeded.');
    }
    if (avatarIssue && buildDiagnostics) {
      const withDiagnostic = `${diagnosticHtml(avatarLastSuccessfulStage, avatarFailureStage ?? stage, avatarIssue)}${html}`;
      if (withDiagnostic.length <= 30_000) html = withDiagnostic;
    }
    lastSuccessfulStage = stage; eventLog(stage);

    if (cancelled) return;
    stage = 'Signature inserted';
    regularInsertPending = true;
    try { await insertSignature(html); regularInserted = true; }
    finally { regularInsertPending = false; }
    lastSuccessfulStage = stage; eventLog(stage);
  } catch (error) {
    if (!failureCategory) {
      failureCategory = error instanceof Error && error.message === 'event-timeout' ? 'event-timeout'
        : stage === 'NestedAppAuth available' ? 'nested-app-auth-unavailable'
          : stage === 'MSAL initialized' ? 'msal-initialization-failed'
        : stage === 'Silent authentication' ? 'silent-authentication-failed'
              : stage === 'Silent authentication successful' ? 'silent-authentication-failed'
              : stage === 'Graph profile retrieved' ? 'graph-request-failed'
                : stage === 'Logo loaded and encoded' ? 'logo-processing-failed'
                  : stage === 'Signature generated' ? 'signature-generation-failed'
                    : stage === 'Signature inserted' ? 'signature-insertion-failed'
                      : stage === 'Configuration loaded' ? 'configuration-request-failed' : 'unexpected-error';
    }
  }
  };
  try {
    await timeout(run(), EVENT_TIMEOUT_MS);
  } catch {
    cancelled = true;
    failureCategory ??= 'event-timeout';
  }
  if (failureCategory) {
    eventFailure(stage, failureCategory);
    if (diagnosticEnabled() && !regularInsertPending && !regularInserted) {
      try { await timeout(insertSignature(diagnosticHtml(lastSuccessfulStage, stage, failureCategory)), DIAGNOSTIC_INSERT_TIMEOUT_MS); }
      catch { eventFailure('Diagnostic insertion', 'signature-insertion-failed'); }
    }
  }
  finish();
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
