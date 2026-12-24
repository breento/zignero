import { createNestablePublicClientApplication, type IPublicClientApplication } from '@azure/msal-browser';
import type { UserProfile } from '../signature/types';
const clientId = import.meta.env.VITE_ENTRA_CLIENT_ID as string | undefined;
const tenantId = import.meta.env.VITE_ENTRA_TENANT_ID as string | undefined;
let msalApp: IPublicClientApplication | undefined;
async function getApp(): Promise<IPublicClientApplication> {
  if (!clientId) throw new Error('Set VITE_ENTRA_CLIENT_ID in .env.local before connecting to Microsoft 365.');
  if (!tenantId) throw new Error('Set VITE_ENTRA_TENANT_ID in .env.local before connecting to Microsoft 365.');
  if (!Office.context.requirements.isSetSupported('NestedAppAuth', '1.1')) throw new Error('This Outlook version does not support secure Nested App Authentication. Update Outlook to a supported version.');
  msalApp ??= await createNestablePublicClientApplication({ auth: { clientId, authority: `https://login.microsoftonline.com/${tenantId}`, redirectUri: `brk-multihub://${location.host}` } });
  return msalApp;
}
async function getToken(): Promise<string> {
  const app = await getApp();
  const accounts = app.getAllAccounts();
  const request = { scopes: ['User.Read'], ...(accounts[0] ? { account: accounts[0] } : {}) };
  try { const result = await app.acquireTokenSilent(request); return result.accessToken; }
  catch { const result = await app.acquireTokenPopup(request); return result.accessToken; }
}
export async function fetchProfile(): Promise<UserProfile> {
  const token = await getToken();
  const response = await fetch('https://graph.microsoft.com/v1.0/me?$select=displayName,jobTitle,department,companyName,mail,userPrincipalName,businessPhones,mobilePhone,officeLocation,streetAddress,postalCode,city', { headers: { Authorization: `Bearer ${token}` } });
  if (!response.ok) throw new Error(response.status === 403 ? 'Microsoft Graph denied profile access. Check User.Read consent.' : `Microsoft Graph profile request failed (${response.status}).`);
  const raw = await response.json() as Record<string, unknown>;
  let photoDataUrl: string | undefined;
  try {
    const photo = await fetch('https://graph.microsoft.com/v1.0/me/photo/$value', { headers: { Authorization: `Bearer ${token}` } });
    if (photo.ok) { const blob = await photo.blob(); if (blob.size <= 180_000 && blob.type.startsWith('image/')) photoDataUrl = await blobToDataUrl(blob); }
  } catch { /* A missing photo is an expected Graph outcome. */ }
  return {
    displayName: string(raw.displayName) || string(raw.userPrincipalName) || 'Your name', jobTitle: string(raw.jobTitle), department: string(raw.department),
    companyName: string(raw.companyName), email: string(raw.mail) || string(raw.userPrincipalName), businessPhones: Array.isArray(raw.businessPhones) ? raw.businessPhones.filter((x): x is string => typeof x === 'string') : [],
    mobilePhone: string(raw.mobilePhone), officeLocation: string(raw.officeLocation), streetAddress: string(raw.streetAddress), postalCode: string(raw.postalCode), city: string(raw.city), photoDataUrl
  };
}
function string(value: unknown): string | undefined { return typeof value === 'string' && value.trim() ? value : undefined; }
function blobToDataUrl(blob: Blob): Promise<string> { return new Promise((resolve, reject) => { const reader = new FileReader(); reader.onload = () => resolve(String(reader.result)); reader.onerror = () => reject(new Error('Could not read profile photo.')); reader.readAsDataURL(blob); }); }
