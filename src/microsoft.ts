import { providerFetch } from "./provider-fetch";
// Microsoft identity platform: scopes, the consent URL, token exchange and refresh, and who owns a mailbox (Graph /me).
// It mirrors google.ts. The mail calls are in graph.ts and the browser flow is in microsoft-link.ts.
// The app's client id and secret are passed in; hub.ts decides whether they come from env or from the owner's saved values.

import type { Env } from "./env";
import { FILE_SCOPES } from "./files-tools";
import type { TokenResponse } from "./google";

export const DEFAULT_LOGIN_BASE = "https://login.microsoftonline.com";
export const DEFAULT_GRAPH_BASE = "https://graph.microsoft.com";
// "common" signs in work, school and personal Microsoft accounts with one app registration.
const TENANT = "common";

/** Graph permission names that Postie asks for. */
export const MS_SCOPES = {
  user: "User.Read",
  read: "Mail.Read",
  readWrite: "Mail.ReadWrite",
  send: "Mail.Send",
  settingsRead: "MailboxSettings.Read",
  settingsWrite: "MailboxSettings.ReadWrite",
  contactsRead: "Contacts.Read",
  contactsWrite: "Contacts.ReadWrite",
  people: "People.Read",
  tasksRead: "Tasks.Read",
  tasksWrite: "Tasks.ReadWrite",
} as const;

// Status "ok" needs all of these. MailboxSettings.Read lists categories (labels) and inbox rules.
export const MS_BASE_SCOPES: string[] = [MS_SCOPES.user, MS_SCOPES.readWrite, MS_SCOPES.send, MS_SCOPES.settingsRead];
/** OpenID scopes for sign-in. offline_access is what makes Microsoft issue a refresh token. */
export const MS_SIGN_IN_SCOPES = ["openid", "email", "offline_access"];

/** The owner's Microsoft app registration credentials. */
export interface MicrosoftClient {
  clientId: string;
  clientSecret: string;
  // Set by server variables, so a new secret goes there and not on the accounts page.
  fromEnv?: boolean;
}

const replaceSecret = (fromEnv?: boolean) =>
  `Create a new client secret in the Microsoft Entra admin center, then ${fromEnv ? "set MICROSOFT_CLIENT_SECRET on the server to its Value" : "save its Value on the accounts page under Provider apps"}. Accounts do not need linking again.`;

export interface SecretWarning {
  state: "expiring" | "expired";
  text: string;
}

const DAY_MS = 86_400_000;
const WARN_DAYS = 30;

/** What to say at `now` about a saved client secret that expires on `expires` (YYYY-MM-DD), or null when there is nothing to say. Counts whole UTC days; the secret counts as expired from the day after. */
export function secretWarning(expires: string | null, now: number): SecretWarning | null {
  if (!expires) return null;
  const days = Date.parse(expires) / DAY_MS - Math.floor(now / DAY_MS);
  if (days > WARN_DAYS) return null;
  if (days < 0) return { state: "expired", text: `The Microsoft app secret expired on ${expires}. ${replaceSecret()}` };
  const when = days === 0 ? "today" : days === 1 ? "tomorrow" : `in ${days} days`;
  return { state: "expiring", text: `The Microsoft app secret expires on ${expires} (${when}). ${replaceSecret()}` };
}

/** `code` is Microsoft's error code (for example invalid_grant) or one of this file's own codes such as no_identity. */
export class MicrosoftAuthError extends Error {
  constructor(
    message: string,
    readonly code: string,
  ) {
    super(message);
  }
}

const loginBase = (env: Env) => (env.MICROSOFT_LOGIN_BASE || DEFAULT_LOGIN_BASE).replace(/\/$/, "");
/** Base URL of Microsoft Graph. Env can override it (tests); a trailing slash is removed. */
export const graphBase = (env: Env) => (env.GRAPH_API_BASE || DEFAULT_GRAPH_BASE).replace(/\/$/, "");

// Graph may answer with full resource URLs (https://graph.microsoft.com/Mail.Read) or short names; keep short names.
export function normaliseScopes(scope: string | undefined): string[] {
  return (scope ?? "")
    .split(/\s+/)
    .filter(Boolean)
    .map((s) => s.replace(/^https:\/\/graph\.microsoft\.com\//i, ""));
}

// A write permission includes the matching read permission, so Mail.ReadWrite satisfies a need for Mail.Read.
const IMPLIED: Record<string, string> = {
  "files.read": "files.readwrite",
  [MS_SCOPES.read.toLowerCase()]: MS_SCOPES.readWrite.toLowerCase(),
  [MS_SCOPES.settingsRead.toLowerCase()]: MS_SCOPES.settingsWrite.toLowerCase(),
  // MS_CALENDAR_SCOPES in calendar-tools.ts, written out here because that module imports this one through graph.ts.
  "calendars.read": "calendars.readwrite",
  [FILE_SCOPES.microsoft.read.toLowerCase()]: FILE_SCOPES.microsoft.write.toLowerCase(),
  [MS_SCOPES.contactsRead.toLowerCase()]: MS_SCOPES.contactsWrite.toLowerCase(),
  [MS_SCOPES.tasksRead.toLowerCase()]: MS_SCOPES.tasksWrite.toLowerCase(),
};

/** True when `required` was granted, or a permission that includes it was. Compared without case. */
export function hasMsScope(granted: string[], required: string): boolean {
  const have = new Set(granted.map((s) => s.toLowerCase()));
  const need = required.toLowerCase();
  return have.has(need) || (IMPLIED[need] !== undefined && have.has(IMPLIED[need]));
}

/** Builds the consent URL. The caller supplies redirect_uri, scope, state and the other parameters. */
export function microsoftAuthUrl(env: Env, clientId: string, params: Record<string, string>): string {
  const url = new URL(`${loginBase(env)}/${TENANT}/oauth2/v2.0/authorize`);
  url.search = new URLSearchParams({ client_id: clientId, response_type: "code", response_mode: "query", ...params }).toString();
  return url.toString();
}

/** Posts to the token endpoint. A refusal throws MicrosoftAuthError carrying only Microsoft's error code. */
async function tokenRequest(env: Env, client: MicrosoftClient, form: Record<string, string>): Promise<TokenResponse> {
  const res = await providerFetch(env, `${loginBase(env)}/${TENANT}/oauth2/v2.0/token`, {
    method: "POST",
    ...(form.grant_type === "refresh_token" ? { redirect: "manual" as const } : {}),
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: client.clientId, client_secret: client.clientSecret, ...form }),
  });
  const data = (await res.json().catch(() => ({}))) as TokenResponse & { error?: string; error_description?: string; error_codes?: unknown };
  if (!res.ok) {
    // AADSTS50173 (password changed or tokens revoked) means a dead grant whatever error it comes with.
    const revoked = (Array.isArray(data.error_codes) && data.error_codes.includes(50173)) || /\bAADSTS50173\b/.test(String(data.error_description ?? ""));
    const code = revoked ? "invalid_grant" : data.error || "token_error";
    // This is about the app, not the account, so it is not in DEAD_GRANT.
    if (code === "invalid_client") throw new MicrosoftAuthError(`Microsoft refused the app secret (invalid_client). It has expired or does not match the app. ${replaceSecret(client.fromEnv)}`, code);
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
/**
 * Throws MicrosoftAuthError (no_identity) when Graph refuses or gives no usable address.
 * `sub` is the Graph user id with an ms: prefix, which isMicrosoftSub uses to tell the providers apart.
 */
export async function microsoftIdentity(env: Env, accessToken: string): Promise<MicrosoftIdentity> {
  const res = await providerFetch(env, `${graphBase(env)}/v1.0/me?$select=id,mail,userPrincipalName`, { headers: { authorization: `Bearer ${accessToken}` } });
  if (!res.ok) throw new MicrosoftAuthError(`Microsoft Graph answered ${res.status} for the signed-in user`, "no_identity");
  const me = (await res.json().catch(() => ({}))) as { id?: string; mail?: string | null; userPrincipalName?: string };
  // A guest's UPN looks like name_domain#EXT#@tenant and is no mailbox address.
  const upn = me.userPrincipalName && !/#ext#/i.test(me.userPrincipalName) ? me.userPrincipalName : "";
  const email = (me.mail || upn).trim().toLowerCase();
  if (typeof me.id !== "string" || !me.id || !/^[^@\s]+@[^@\s]+$/.test(email)) throw new MicrosoftAuthError("Microsoft did not say which mailbox this is", "no_identity");
  return { sub: `ms:${me.id}`, email };
}

export const isMicrosoftSub = (sub: string) => sub.startsWith("ms:");
