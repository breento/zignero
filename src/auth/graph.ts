import { createNestablePublicClientApplication, type IPublicClientApplication } from '@azure/msal-browser';
import { encodeBase64 } from '../signature/base64';
import type { UserProfile } from '../signature/types';
const clientId = import.meta.env.VITE_ENTRA_CLIENT_ID as string | undefined;
const tenantId = import.meta.env.VITE_ENTRA_TENANT_ID as string | undefined;
const configuredRedirectUri = import.meta.env.VITE_NAA_REDIRECT_URI as string | undefined;
let msalApp: IPublicClientApplication | undefined;
export type PhotoDiagnostic = 'available' | 'not-found' | 'graph-request-failed' | 'unsupported-format' | 'too-large';
export type GraphPhotoStage = 'Graph photo requested' | 'Graph photo retrieved';
export interface GraphProfileResult { profile: UserProfile; photoDiagnostic?: PhotoDiagnostic }
export type AuthRuntimeStage = 'NestedAppAuth available' | 'NestedAppAuth unavailable' | 'MSAL initialized' | 'MSAL initialization failed';
async function getApp(onRuntimeStage?: (stage: AuthRuntimeStage) => void): Promise<IPublicClientApplication> {
  if (!clientId || !tenantId) {
    onRuntimeStage?.('MSAL initialization failed');
    throw new Error('Configure the Entra application identifiers before connecting to Microsoft 365.');
  }
  if (!Office.context.requirements.isSetSupported('NestedAppAuth', '1.1')) {
    onRuntimeStage?.('NestedAppAuth unavailable');
    throw new Error('This Outlook version does not support secure Nested App Authentication. Update Outlook to a supported version.');
  }
  onRuntimeStage?.('NestedAppAuth available');
  const redirectUri = configuredRedirectUri || (typeof location !== 'undefined' && location.host ? `brk-multihub://${location.host}` : undefined);
  if (!redirectUri) {
    onRuntimeStage?.('MSAL initialization failed');
    throw new Error('Set VITE_NAA_REDIRECT_URI for this event runtime.');
  }
  try {
    msalApp ??= await createNestablePublicClientApplication({ auth: { clientId, authority: `https://login.microsoftonline.com/${tenantId}`, redirectUri } });
  } catch (error) {
    onRuntimeStage?.('MSAL initialization failed');
    throw error;
  }
  onRuntimeStage?.('MSAL initialized');
  return msalApp;
}
async function getToken(allowInteraction = true, options: { onSilentAuth?: (state: 'started' | 'completed' | 'failed') => void; onRuntimeStage?: (stage: AuthRuntimeStage) => void } = {}): Promise<string> {
  options.onSilentAuth?.('started');
  let app: IPublicClientApplication | undefined;
  try {
    app = await getApp(options.onRuntimeStage);
    const accounts = app.getAllAccounts();
    const request = { scopes: ['User.Read'], ...(accounts[0] ? { account: accounts[0] } : {}) };
    const result = await app.acquireTokenSilent(request);
    options.onSilentAuth?.('completed');
    return result.accessToken;
  }
  catch (error) {
    options.onSilentAuth?.('failed');
    if (!allowInteraction) throw error;
    app ??= await getApp(options.onRuntimeStage);
    const accounts = app.getAllAccounts();
    const request = { scopes: ['User.Read'], ...(accounts[0] ? { account: accounts[0] } : {}) };
    const result = await app.acquireTokenPopup(request); return result.accessToken;
  }
}
async function fetchPhoto(token: string, options: { onPhotoStep?: (stage: GraphPhotoStage, succeeded: boolean) => void; includeDataUrl?: boolean } = {}): Promise<{ photoBytes?: Uint8Array; photoMimeType?: string; photoDataUrl?: string; diagnostic: PhotoDiagnostic }> {
  const onPhotoStep = options.onPhotoStep;
  onPhotoStep?.('Graph photo requested', false);
  let response: Response;
  try { response = await fetch('https://graph.microsoft.com/v1.0/me/photos/96x96/$value', { headers: { Authorization: `Bearer ${token}` } }); }
  catch { return { diagnostic: 'graph-request-failed' }; }
  if (response.status === 404) return { diagnostic: 'not-found' };
  if (!response.ok) return { diagnostic: 'graph-request-failed' };
  const contentType = (response.headers.get('content-type') ?? '').split(';', 1)[0].trim().toLowerCase();
  if (!contentType.startsWith('image/')) return { diagnostic: 'unsupported-format' };
  const declaredBytes = Number(response.headers.get('content-length'));
  if (Number.isFinite(declaredBytes) && declaredBytes > 256_000) return { diagnostic: 'too-large' };
  let bytes: ArrayBuffer;
  try { bytes = await response.arrayBuffer(); }
  catch { return { diagnostic: 'graph-request-failed' }; }
  if (bytes.byteLength > 256_000) return { diagnostic: 'too-large' };
  onPhotoStep?.('Graph photo retrieved', true);
  try {
    const photoBytes = new Uint8Array(bytes);
    return {
      photoBytes, photoMimeType: contentType,
      ...(options.includeDataUrl === false ? {} : { photoDataUrl: `data:${contentType};base64,${encodeBase64(photoBytes)}` }),
      diagnostic: 'available'
    };
  }
  catch { return { diagnostic: 'graph-request-failed' }; }
}
export async function fetchProfile(options: { allowInteraction?: boolean; includePhoto?: boolean; includePhotoDataUrl?: boolean; onSilentAuth?: (state: 'started' | 'completed' | 'failed') => void; onRuntimeStage?: (stage: AuthRuntimeStage) => void; onGraphRequestStarted?: () => void; onProfileRetrieved?: () => void; onPhotoStep?: (stage: GraphPhotoStage, succeeded: boolean) => void } = {}): Promise<GraphProfileResult> {
  const token = await getToken(options.allowInteraction !== false, options);
  options.onGraphRequestStarted?.();
  const response = await fetch('https://graph.microsoft.com/v1.0/me?$select=displayName,jobTitle,department,companyName,mail,userPrincipalName,businessPhones,mobilePhone,officeLocation,streetAddress,postalCode,city', { headers: { Authorization: `Bearer ${token}` } });
  if (!response.ok) throw new Error(response.status === 403 ? 'Microsoft Graph denied profile access. Check User.Read consent.' : `Microsoft Graph profile request failed (${response.status}).`);
  const raw = await response.json() as Record<string, unknown>;
  options.onProfileRetrieved?.();
  const photo = options.includePhoto === false ? undefined : await fetchPhoto(token, { onPhotoStep: options.onPhotoStep, includeDataUrl: options.includePhotoDataUrl });
  const profile: UserProfile = {
    displayName: string(raw.displayName) || string(raw.userPrincipalName) || 'Your name', jobTitle: string(raw.jobTitle), department: string(raw.department),
    companyName: string(raw.companyName), email: string(raw.mail) || string(raw.userPrincipalName), businessPhones: Array.isArray(raw.businessPhones) ? raw.businessPhones.filter((x): x is string => typeof x === 'string') : [],
    mobilePhone: string(raw.mobilePhone), officeLocation: string(raw.officeLocation), streetAddress: string(raw.streetAddress), postalCode: string(raw.postalCode), city: string(raw.city),
    photoDataUrl: photo?.photoDataUrl, photoBytes: photo?.photoBytes, photoMimeType: photo?.photoMimeType
  };
  return { profile, photoDiagnostic: photo?.diagnostic };
}
function string(value: unknown): string | undefined { return typeof value === 'string' && value.trim() ? value : undefined; }
