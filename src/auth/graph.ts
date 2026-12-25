import { createNestablePublicClientApplication, type IPublicClientApplication } from '@azure/msal-browser';
import type { UserProfile } from '../signature/types';
const clientId = import.meta.env.VITE_ENTRA_CLIENT_ID as string | undefined;
const tenantId = import.meta.env.VITE_ENTRA_TENANT_ID as string | undefined;
let msalApp: IPublicClientApplication | undefined;
export type PhotoDiagnostic = 'available' | 'not-found' | 'graph-request-failed' | 'unsupported-format' | 'too-large';
export interface GraphProfileResult { profile: UserProfile; photoDiagnostic: PhotoDiagnostic }
async function getApp(): Promise<IPublicClientApplication> {
  if (!clientId) throw new Error('Set VITE_ENTRA_CLIENT_ID in .env.local before connecting to Microsoft 365.');
  if (!tenantId) throw new Error('Set VITE_ENTRA_TENANT_ID in .env.local before connecting to Microsoft 365.');
  if (!Office.context.requirements.isSetSupported('NestedAppAuth', '1.1')) throw new Error('This Outlook version does not support secure Nested App Authentication. Update Outlook to a supported version.');
  msalApp ??= await createNestablePublicClientApplication({ auth: { clientId, authority: `https://login.microsoftonline.com/${tenantId}`, redirectUri: `brk-multihub://${location.host}` } });
  return msalApp;
}
async function getToken(allowInteraction = true, onSilentAuth?: (state: 'started' | 'completed' | 'failed') => void): Promise<string> {
  onSilentAuth?.('started');
  let app: IPublicClientApplication | undefined;
  try {
    app = await getApp();
    const accounts = app.getAllAccounts();
    const request = { scopes: ['User.Read'], ...(accounts[0] ? { account: accounts[0] } : {}) };
    const result = await app.acquireTokenSilent(request);
    onSilentAuth?.('completed');
    return result.accessToken;
  }
  catch (error) {
    onSilentAuth?.('failed');
    if (!allowInteraction) throw error;
    app ??= await getApp();
    const accounts = app.getAllAccounts();
    const request = { scopes: ['User.Read'], ...(accounts[0] ? { account: accounts[0] } : {}) };
    const result = await app.acquireTokenPopup(request); return result.accessToken;
  }
}
async function fetchPhoto(token: string): Promise<{ photoDataUrl?: string; diagnostic: PhotoDiagnostic }> {
  let response: Response;
  try { response = await fetch('https://graph.microsoft.com/v1.0/me/photos/96x96/$value', { headers: { Authorization: `Bearer ${token}` } }); }
  catch { return { diagnostic: 'graph-request-failed' }; }
  if (response.status === 404) return { diagnostic: 'not-found' };
  if (!response.ok) return { diagnostic: 'graph-request-failed' };
  const contentType = response.headers.get('content-type')?.toLowerCase() || '';
  if (!contentType.startsWith('image/')) return { diagnostic: 'unsupported-format' };
  let blob: Blob;
  try { blob = await response.blob(); }
  catch { return { diagnostic: 'graph-request-failed' }; }
  if (blob.size > 256_000) return { diagnostic: 'too-large' };
  try { return { photoDataUrl: await blobToDataUrl(blob), diagnostic: 'available' }; }
  catch { return { diagnostic: 'graph-request-failed' }; }
}
export async function fetchProfile(options: { allowInteraction?: boolean; onSilentAuth?: (state: 'started' | 'completed' | 'failed') => void } = {}): Promise<GraphProfileResult> {
  const token = await getToken(options.allowInteraction !== false, options.onSilentAuth);
  const response = await fetch('https://graph.microsoft.com/v1.0/me?$select=displayName,jobTitle,department,companyName,mail,userPrincipalName,businessPhones,mobilePhone,officeLocation,streetAddress,postalCode,city', { headers: { Authorization: `Bearer ${token}` } });
  if (!response.ok) throw new Error(response.status === 403 ? 'Microsoft Graph denied profile access. Check User.Read consent.' : `Microsoft Graph profile request failed (${response.status}).`);
  const raw = await response.json() as Record<string, unknown>;
  const photo = await fetchPhoto(token);
  const profile: UserProfile = {
    displayName: string(raw.displayName) || string(raw.userPrincipalName) || 'Your name', jobTitle: string(raw.jobTitle), department: string(raw.department),
    companyName: string(raw.companyName), email: string(raw.mail) || string(raw.userPrincipalName), businessPhones: Array.isArray(raw.businessPhones) ? raw.businessPhones.filter((x): x is string => typeof x === 'string') : [],
    mobilePhone: string(raw.mobilePhone), officeLocation: string(raw.officeLocation), streetAddress: string(raw.streetAddress), postalCode: string(raw.postalCode), city: string(raw.city), photoDataUrl: photo.photoDataUrl
  };
  return { profile, photoDiagnostic: photo.diagnostic };
}
function string(value: unknown): string | undefined { return typeof value === 'string' && value.trim() ? value : undefined; }
function blobToDataUrl(blob: Blob): Promise<string> { return new Promise((resolve, reject) => { const reader = new FileReader(); reader.onload = () => resolve(String(reader.result)); reader.onerror = () => reject(new Error('Could not read profile photo.')); reader.readAsDataURL(blob); }); }
