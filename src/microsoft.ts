import type { Env } from "./env";
import type { TokenResponse } from "./google";

export const DEFAULT_LOGIN_BASE = "https://login.microsoftonline.com";
export const DEFAULT_GRAPH_BASE = "https://graph.microsoft.com";
// "common" signs in work, school and personal Microsoft accounts with one app registration.
const TENANT = "common";

export const MS_SCOPES = {
  user: "User.Read",
  read: "Mail.Read",
  readWrite: "Mail.ReadWrite",
  send: "Mail.Send",
  settingsRead: "MailboxSettings.Read",
  settingsWrite: "MailboxSettings.ReadWrite",
} as const;

// Status "ok" needs all of these. MailboxSettings.Read lists categories (labels) and inbox rules.
export const MS_BASE_SCOPES: string[] = [MS_SCOPES.user, MS_SCOPES.readWrite, MS_SCOPES.send, MS_SCOPES.settingsRead];
export const MS_SIGN_IN_SCOPES = ["openid", "email", "offline_access"];

export interface MicrosoftClient {
  clientId: string;
  clientSecret: string;
}

export class MicrosoftAuthError extends Error {
  constructor(
    message: string,
    readonly code: string,
  ) {
    super(message);
  }
}

const loginBase = (env: Env) => (env.MICROSOFT_LOGIN_BASE || DEFAULT_LOGIN_BASE).replace(/\/$/, "");
export const graphBase = (env: Env) => (env.GRAPH_API_BASE || DEFAULT_GRAPH_BASE).replace(/\/$/, "");

// Graph may answer with full resource URLs (https://graph.microsoft.com/Mail.Read) or short names; keep short names.
export function normaliseScopes(scope: string | undefined): string[] {
  return (scope ?? "")
    .split(/\s+/)
    .filter(Boolean)
    .map((s) => s.replace(/^https:\/\/graph\.microsoft\.com\//i, ""));
}

const IMPLIED: Record<string, string> = {
  [MS_SCOPES.read.toLowerCase()]: MS_SCOPES.readWrite.toLowerCase(),
  [MS_SCOPES.settingsRead.toLowerCase()]: MS_SCOPES.settingsWrite.toLowerCase(),
};

export function hasMsScope(granted: string[], required: string): boolean {
  const have = new Set(granted.map((s) => s.toLowerCase()));
  const need = required.toLowerCase();
  return have.has(need) || (IMPLIED[need] !== undefined && have.has(IMPLIED[need]));
}

export function microsoftAuthUrl(env: Env, clientId: string, params: Record<string, string>): string {
  const url = new URL(`${loginBase(env)}/${TENANT}/oauth2/v2.0/authorize`);
  url.search = new URLSearchParams({ client_id: clientId, response_type: "code", response_mode: "query", ...params }).toString();
  return url.toString();
}

async function tokenRequest(env: Env, client: MicrosoftClient, form: Record<string, string>): Promise<TokenResponse> {
  const res = await fetch(`${loginBase(env)}/${TENANT}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: client.clientId, client_secret: client.clientSecret, ...form }),
  });
  const data = (await res.json().catch(() => ({}))) as TokenResponse & { error?: string; error_description?: string };
  if (!res.ok) {
    const code = data.error || "token_error";
    // Entra error descriptions carry trace and correlation ids; the code is enough for the owner.
    throw new MicrosoftAuthError(`Microsoft token endpoint refused the request (${code})`, code);
  }
  if (typeof data.access_token !== "string") throw new MicrosoftAuthError("Microsoft sent no access token", "token_error");
  return data;
}

export const exchangeMicrosoftCode = (env: Env, client: MicrosoftClient, code: string, redirectUri: string, scopes: string[]) =>
  tokenRequest(env, client, { grant_type: "authorization_code", code, redirect_uri: redirectUri, scope: scopes.join(" ") });

// Microsoft rotates refresh tokens: a new one usually comes back and replaces the stored one.
export const refreshMicrosoftToken = (env: Env, client: MicrosoftClient, refreshToken: string, scopes: string[]) =>
  tokenRequest(env, client, { grant_type: "refresh_token", refresh_token: refreshToken, scope: ["offline_access", ...scopes].join(" ") });

// Errors that mean the stored grant is gone and the mailbox must be linked again.
export const DEAD_GRANT = new Set(["invalid_grant", "interaction_required", "consent_required"]);

export interface MicrosoftIdentity {
  sub: string;
  email: string;
}

// The access token came straight from the token endpoint over TLS; /me says whose mailbox it opens.
export async function microsoftIdentity(env: Env, accessToken: string): Promise<MicrosoftIdentity> {
  const res = await fetch(`${graphBase(env)}/v1.0/me?$select=id,mail,userPrincipalName`, { headers: { authorization: `Bearer ${accessToken}` } });
  if (!res.ok) throw new MicrosoftAuthError(`Microsoft Graph answered ${res.status} for the signed-in user`, "no_identity");
  const me = (await res.json().catch(() => ({}))) as { id?: string; mail?: string | null; userPrincipalName?: string };
  // A guest's UPN looks like name_domain#EXT#@tenant and is no mailbox address.
  const upn = me.userPrincipalName && !/#ext#/i.test(me.userPrincipalName) ? me.userPrincipalName : "";
  const email = (me.mail || upn).trim().toLowerCase();
  if (typeof me.id !== "string" || !me.id || !/^[^@\s]+@[^@\s]+$/.test(email)) throw new MicrosoftAuthError("Microsoft did not say which mailbox this is", "no_identity");
  return { sub: `ms:${me.id}`, email };
}

export const isMicrosoftSub = (sub: string) => sub.startsWith("ms:");
