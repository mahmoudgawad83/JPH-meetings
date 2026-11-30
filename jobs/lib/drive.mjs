// Read-only Google Drive access with a service account (secret GOOGLE_SA_KEY = the service account's JSON key).
// The SAP file is shared with the service account's address as Viewer; nothing else in Drive is visible to it.
import crypto from 'node:crypto';

const RAW = process.env.GOOGLE_SA_KEY || '';
export const driveConfigured = Boolean(RAW.trim());
const b64url = (b) => Buffer.from(b).toString('base64').replace(/=+$/, '').replace(/\+/g, '-').replace(/\//g, '_');
let cached = null;

async function token() {
  if (cached && cached.exp > Date.now() + 60e3) return cached.token;
  let key;
  try { key = JSON.parse(RAW); } catch { throw new Error('GOOGLE_SA_KEY is not the JSON key of a service account'); }
  const now = Math.floor(Date.now() / 1000);
  const head = b64url(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const claim = b64url(JSON.stringify({ iss: key.client_email, scope: 'https://www.googleapis.com/auth/drive.readonly', aud: 'https://oauth2.googleapis.com/token', iat: now, exp: now + 3600 }));
  const sig = b64url(crypto.sign('RSA-SHA256', Buffer.from(`${head}.${claim}`), key.private_key));
  const r = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: `${head}.${claim}.${sig}` }),
  });
  const j = await r.json();
  if (!r.ok) throw new Error(`Google sign-in failed: ${j.error_description || j.error}`);
  cached = { token: j.access_token, exp: Date.now() + (j.expires_in || 3600) * 1000 };
  return cached.token;
}
export const serviceAccountEmail = () => { try { return JSON.parse(RAW).client_email || ''; } catch { return ''; } };

// Link (…/d/<id>/…, ?id=<id>) or bare id → file id.
export function fileIdFrom(text) {
  const s = String(text || '').trim();
  const m = s.match(/\/d\/([A-Za-z0-9_-]{20,})/) || s.match(/[?&]id=([A-Za-z0-9_-]{20,})/);
  if (m) return m[1];
  return /^[A-Za-z0-9_-]{20,}$/.test(s) ? s : '';
}

export async function fileInfo(id) {
  const r = await fetch(`https://www.googleapis.com/drive/v3/files/${id}?fields=id,name,mimeType,modifiedTime,size&supportsAllDrives=true`, { headers: { Authorization: `Bearer ${await token()}` } });
  const j = await r.json().catch(() => ({}));
  if (r.status === 404) throw new Error(`File not found: share it with ${serviceAccountEmail()} (Viewer) and check the link`);
  if (!r.ok) throw new Error(`Drive error ${r.status}: ${j.error?.message || ''}`);
  return j;
}

// Returns { buffer, kind: 'xlsx' | 'csv' } (Google Sheets are exported as .xlsx).
export async function download(info) {
  const isSheet = info.mimeType === 'application/vnd.google-apps.spreadsheet';
  const url = isSheet
    ? `https://www.googleapis.com/drive/v3/files/${info.id}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
    : `https://www.googleapis.com/drive/v3/files/${info.id}?alt=media&supportsAllDrives=true`;
  const r = await fetch(url, { headers: { Authorization: `Bearer ${await token()}` } });
  if (!r.ok) throw new Error(`Drive download failed (${r.status})`);
  const buffer = Buffer.from(await r.arrayBuffer());
  const csv = !isSheet && (/csv|text\//i.test(info.mimeType) || /\.csv$/i.test(info.name));
  return { buffer, kind: csv ? 'csv' : 'xlsx' };
}
