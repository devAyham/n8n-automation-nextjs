import { config } from "./config";

/**
 * Microsoft Graph client. Replaces the n8n "MicroSoft Entra Graph Auth" OAuth2
 * credential with a client-credentials (app-only) token, cached until expiry.
 * One function per Graph call the workflow makes.
 */

interface TokenCache {
  token: string;
  expiresAt: number; // epoch ms
}
let tokenCache: TokenCache | null = null;

// CloudWatch debug logging for every Graph HTTP call. Never logs the bearer token
// or client secret — only method, URL, and response status.
const dlog = (msg: string): void => console.log(`[graph] ${msg}`);

async function getToken(): Promise<string> {
  const now = Date.now();
  if (tokenCache && tokenCache.expiresAt > now + 60_000) {
    return tokenCache.token;
  }

  const url = `https://login.microsoftonline.com/${config.ms.tenantId}/oauth2/v2.0/token`;
  const form = new URLSearchParams({
    client_id: config.ms.clientId,
    client_secret: config.ms.clientSecret,
    scope: config.ms.scope,
    grant_type: "client_credentials",
  });

  const res = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: form.toString(),
  });
  if (!res.ok) {
    const detail = await res.text().catch(() => "");
    throw new Error(`Graph token request failed (${res.status}): ${detail.slice(0, 400)}`);
  }
  const data = (await res.json()) as { access_token: string; expires_in: number };
  tokenCache = {
    token: data.access_token,
    expiresAt: now + data.expires_in * 1000,
  };
  return tokenCache.token;
}

async function authHeaders(): Promise<Record<string, string>> {
  return { Authorization: `Bearer ${await getToken()}` };
}

/** GET a Graph URL and parse JSON. Throws on non-2xx unless `neverError`. */
async function graphGetJson(url: string, opts: { neverError?: boolean } = {}): Promise<any> {
  const res = await fetch(url, { headers: await authHeaders() });
  const data = await res.json().catch(() => ({}));
  dlog(`GET ${url} -> ${res.status}`);
  if (!res.ok && !opts.neverError) {
    throw new Error(`Graph GET ${url} failed (${res.status}): ${JSON.stringify(data).slice(0, 400)}`);
  }
  return data; // on error + neverError, this carries { error: {...} } (mirrors n8n)
}

const enc = (v: string): string => encodeURIComponent(v);

/* ---- Get User By Email ---- */
export async function getUserByEmail(email: string): Promise<{ value: any[] }> {
  const filter = enc(`mail eq '${email}' or userPrincipalName eq '${email}'`);
  const select = enc("id,displayName,mail,userPrincipalName");
  const url = `${config.ms.graphBase}/users?$filter=${filter}&$select=${select}&$top=1`;
  return graphGetJson(url);
}

/* ---- List Recording Files (OneDrive /Recordings) ---- */
export async function listRecordingFiles(userId: string): Promise<{ value: any[] }> {
  const select = enc("id,name,createdDateTime,webUrl,source,file");
  const orderby = enc("lastModifiedDateTime desc");
  const url =
    `${config.ms.graphBase}/users/${enc(userId)}/drive/root:/Recordings:/children` +
    `?$select=${select}&$top=200&$orderby=${orderby}`;
  return graphGetJson(url);
}

/* ---- Share Recording Org-Wide (createLink) — best-effort ---- */
export async function createShareLink(userId: string, itemId: string): Promise<string | null> {
  try {
    const url = `${config.ms.graphBase}/users/${enc(userId)}/drive/items/${enc(itemId)}/createLink`;
    const res = await fetch(url, {
      method: "POST",
      headers: { ...(await authHeaders()), "Content-Type": "application/json" },
      body: JSON.stringify({ type: "view", scope: "organization" }),
    });
    dlog(`POST createLink item=${itemId} -> ${res.status}`);
    if (!res.ok) return null;
    const data = (await res.json()) as { link?: { webUrl?: string } };
    return data.link?.webUrl ?? null;
  } catch {
    return null;
  }
}

/* ---- Resolve Online Meeting by JoinWebUrl (neverError, like the n8n node) ---- */
export async function resolveOnlineMeeting(
  userId: string,
  filterValue: string,
): Promise<{ value?: any[]; error?: { message?: string } }> {
  const filter = enc(`JoinWebUrl eq '${filterValue}'`);
  const url = `${config.ms.graphBase}/users/${enc(userId)}/onlineMeetings?$filter=${filter}`;
  return graphGetJson(url, { neverError: true });
}

/* ---- List Calendar Events (fallback) ---- */
export async function listCalendarEvents(userId: string): Promise<{ value?: any[]; error?: any }> {
  const select = enc("subject,onlineMeeting,start,end,organizer,attendees");
  const orderby = enc("createdDateTime desc");
  const url =
    `${config.ms.graphBase}/users/${enc(userId)}/events` +
    `?$select=${select}&$orderby=${orderby}&$top=250`;
  return graphGetJson(url, { neverError: true });
}

/* ---- Fetch Transcript List ---- */
export async function listTranscripts(
  userId: string,
  meetingId: string,
): Promise<{ value: any[] }> {
  const url = `${config.ms.graphBase}/users/${enc(userId)}/onlineMeetings/${enc(meetingId)}/transcripts`;
  return graphGetJson(url);
}

/* ---- Download Transcript content as VTT text ---- */
export async function downloadTranscript(contentUrl: string): Promise<string> {
  const url = `${contentUrl}?$format=text/vtt`;
  const res = await fetch(url, { headers: await authHeaders() });
  dlog(`GET transcript content -> ${res.status}`);
  if (!res.ok) {
    const detail = await res.text().catch(() => "");
    throw new Error(`Graph transcript download failed (${res.status}): ${detail.slice(0, 400)}`);
  }
  return res.text();
}
