import { createNestablePublicClientApplication, type IPublicClientApplication } from '@azure/msal-browser';
import { renderClassicDiagnosticFailure, renderClassicDiagnosticSuccess } from './signature';

const clientId = import.meta.env.VITE_ENTRA_CLIENT_ID as string | undefined;
const tenantId = import.meta.env.VITE_ENTRA_TENANT_ID as string | undefined;
const redirectUri = 'brk-multihub://static.onbreento.nl';
const eventTimeoutMs = 45_000;
const insertTimeoutMs = 8_000;

type FailureCategory =
  | 'Zignero – NestedAppAuth unavailable'
  | 'Zignero – MSAL initialization failed'
  | 'Zignero – Silent authentication failed'
  | 'Zignero – Graph request failed'
  | 'Zignero – Event test timed out';

class DiagnosticFailure extends Error {
  constructor(readonly category: FailureCategory) {
    super(category);
  }
}

interface ComposeEvent {
  completed(): void;
}

let msalAppPromise: Promise<IPublicClientApplication> | undefined;

function getMsalApp(): Promise<IPublicClientApplication> {
  if (!clientId || !tenantId) {
    return Promise.reject(new DiagnosticFailure('Zignero – MSAL initialization failed'));
  }
  msalAppPromise ??= createNestablePublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      redirectUri
    }
  }).catch(() => {
    msalAppPromise = undefined;
    throw new DiagnosticFailure('Zignero – MSAL initialization failed');
  });
  return msalAppPromise;
}

async function getProfile(): Promise<{ displayName?: string; jobTitle?: string; department?: string }> {
  if (!Office.context.requirements.isSetSupported('NestedAppAuth', '1.1')) {
    throw new DiagnosticFailure('Zignero – NestedAppAuth unavailable');
  }

  const app = await getMsalApp();
  let accessToken: string;
  try {
    const accounts = app.getAllAccounts();
    const result = await app.acquireTokenSilent({
      scopes: ['User.Read'],
      ...(accounts[0] ? { account: accounts[0] } : {})
    });
    accessToken = result.accessToken;
  } catch {
    throw new DiagnosticFailure('Zignero – Silent authentication failed');
  }

  try {
    const response = await fetch('https://graph.microsoft.com/v1.0/me?$select=displayName,jobTitle,department', {
      headers: { Authorization: `Bearer ${accessToken}` }
    });
    if (!response.ok) throw new Error('Graph request failed');
    const data = await response.json() as Record<string, unknown>;
    return {
      displayName: safeText(data.displayName),
      jobTitle: safeText(data.jobTitle),
      department: safeText(data.department)
    };
  } catch {
    throw new DiagnosticFailure('Zignero – Graph request failed');
  }
}

function safeText(value: unknown): string | undefined {
  return typeof value === 'string' && value.trim() ? value : undefined;
}

function setSignature(html: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const item = Office.context.mailbox?.item;
    const body = item?.body;
    if (!body || typeof body.setSignatureAsync !== 'function') {
      reject(new Error('Signature API unavailable'));
      return;
    }

    let settled = false;
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      reject(new Error('Signature API timed out'));
    }, insertTimeoutMs);

    try {
      body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, (result) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error('Signature API failed'));
      });
    } catch {
      if (!settled) {
        settled = true;
        clearTimeout(timer);
        reject(new Error('Signature API failed'));
      }
    }
  });
}

export async function onNewMessageComposeHandler(event: ComposeEvent): Promise<void> {
  let completed = false;
  let timedOut = false;
  let timeout: ReturnType<typeof setTimeout> | undefined;
  const finish = () => {
    if (completed) return;
    completed = true;
    if (timeout) clearTimeout(timeout);
    try { event.completed(); } catch { /* Office has already ended the runtime. */ }
  };

  try {
    if (!Office.context.requirements.isSetSupported('Mailbox', '1.10')) {
      throw new DiagnosticFailure('Zignero – NestedAppAuth unavailable');
    }

    const result = await Promise.race([
      getProfile().then((profile) => ({ profile })),
      new Promise<never>((_, reject) => {
        timeout = setTimeout(() => {
          timedOut = true;
          reject(new Error('Event timed out'));
        }, eventTimeoutMs);
      })
    ]);
    if (completed) return;
    if (timeout) {
      clearTimeout(timeout);
      timeout = undefined;
    }

    try {
      await setSignature(renderClassicDiagnosticSuccess(result.profile));
    } catch {
      // If Office rejected the insert, a second status insert can also fail. Complete either way.
    }
  } catch (error) {
    if (timedOut) {
      try {
        await setSignature(renderClassicDiagnosticFailure('Zignero – Event test timed out'));
      } catch {
        // The visible diagnostic is best effort when Office's signature API is unavailable.
      }
    } else if (error instanceof DiagnosticFailure) {
      try {
        await setSignature(renderClassicDiagnosticFailure(error.category));
      } catch {
        // The visible diagnostic is best effort when Office's signature API is unavailable.
      }
    }
  } finally {
    finish();
  }
}

if (typeof Office !== 'undefined' && typeof Office.actions?.associate === 'function') {
  Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
  try {
    void Office.onReady().catch(() => undefined);
  } catch {
    // Event registration is synchronous and remains in effect if Office.onReady rejects.
  }
}
