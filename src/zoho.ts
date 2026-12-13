import { providerFetch } from "./provider-fetch";
// Zoho accounts: data centres, scopes, the consent URL, token exchange, refresh and revoke, and whose mailbox a token opens.
// It mirrors microsoft.ts. The mail calls are in zoho-client.ts and zoho-tools.ts.
// The app's client id and secret are passed in; hub.ts decides whether they come from env or from the owner's saved values.

import type { Env } from "./env";
import type { TokenResponse } from "./google";

// The test overrides. When set, each replaces the table host for every data centre.
type ZohoEnv = Env & { ZOHO_ACCOUNTS_BASE?: string; ZOHO_MAIL_BASE?: string };

/** Hosts per Zoho data centre, keyed by the `location` Zoho puts on the callback. Hosts are never taken from request input. */
export const ZOHO_DCS = {
  us: { accounts: "accounts.zoho.com", mail: "mail.zoho.com" },
  eu: { accounts: "accounts.zoho.eu", mail: "mail.zoho.eu" },
  in: { accounts: "accounts.zoho.in", mail: "mail.zoho.in" },
  au: { accounts: "accounts.zoho.com.au", mail: "mail.zoho.com.au" },
  jp: { accounts: "accounts.zoho.jp", mail: "mail.zoho.jp" },
  ca: { accounts: "accounts.zohocloud.ca", mail: "mail.zohocloud.ca" },
  sa: { accounts: "accounts.zoho.sa", mail: "mail.zoho.sa" },
  ae: { accounts: "accounts.zoho.ae", mail: "mail.zoho.ae" },
} as const satisfies Record<string, { accounts: string; mail: string }>;

export type ZohoDc = keyof typeof ZOHO_DCS;

/** The data centre for a callback `location`, or null for one whose mail host is not confirmed (uk, sg, inec, cn and anything else). */
export function zohoDc(location: string | null | undefined): ZohoDc | null {
  const key = (location ?? "").trim().toLowerCase();
  return Object.hasOwn(ZOHO_DCS, key) ? (key as ZohoDc) : null;
}

/** Zoho Mail scopes that Postie asks for. */
export const ZOHO_SCOPES = {
  accounts: "ZohoMail.accounts.READ",
  folders: "ZohoMail.folders.READ",
  tagsRead: "ZohoMail.tags.READ",
  tagsCreate: "ZohoMail.tags.CREATE",
  read: "ZohoMail.messages.READ",
  update: "ZohoMail.messages.UPDATE",
  create: "ZohoMail.messages.CREATE",
  delete: "ZohoMail.messages.DELETE",
} as const;

// Status "ok" needs all of these. messages.CREATE covers both draft and send, so the Send switch is the only gate on sending.
export const ZOHO_BASE_SCOPES: string[] = Object.values(ZOHO_SCOPES);

/** Zoho has answered scope lists with commas and with spaces; both are split. */
export function normaliseZohoScopes(scope: string | undefined): string[] {
  return (scope ?? "").split(/[\s,]+/).filter(Boolean);
}

/** True when `required` was granted, compared without case. `X.ALL` satisfies any `X.<OP>`. */
export function hasZohoScope(granted: string[], required: string): boolean {
  const have = new Set(granted.map((s) => s.toLowerCase()));
  const need = required.toLowerCase();
  if (have.has(need)) return true;
  // Writer requires files.ALL even for a read. Don't treat that bundled grant as a choice to enable Files.
  if (need.startsWith("workdrive.files.") && have.has("zohowriter.documenteditor.all")) return false;
  const dot = need.lastIndexOf(".");
  return dot > 0 && have.has(`${need.slice(0, dot)}.all`);
}

/** The Zoho app's credentials: a Server-based client from the Zoho API console. */
export interface ZohoClientCredentials {
  clientId: string;
  clientSecret: string;
}

/** `code` is Zoho's error code (for example invalid_code) or one of this file's own codes such as no_identity. */
export class ZohoAuthError extends Error {
  constructor(
    message: string,
    readonly code: string,
  ) {
    super(message);
  }
}

// Refresh errors that mean the stored grant is gone and the mailbox must be linked again. Zoho answers a revoked
// or unknown refresh token with invalid_code.
export const ZOHO_DEAD_GRANT = new Set(["invalid_code", "invalid_grant"]);

const base = (override: string | undefined, host: string) => (override || `https://${host}`).replace(/\/$/, "");
/** Base URL of the accounts server for a data centre. */
export const zohoAccountsBase = (env: Env, dc: ZohoDc) => base((env as ZohoEnv).ZOHO_ACCOUNTS_BASE, ZOHO_DCS[dc].accounts);
/** Base URL of the mail server for a data centre, without /api. */
export const zohoMailBase = (env: Env, dc: ZohoDc) => base((env as ZohoEnv).ZOHO_MAIL_BASE, ZOHO_DCS[dc].mail);

/**
 * Builds the consent URL on the us accounts server, which signs in users of every data centre and names theirs in the callback.
 * The caller supplies redirect_uri, scope and state. Zoho wants the scope list joined with commas; spaces are turned into commas.
 */
export function zohoAuthUrl(env: Env, clientId: string, params: Record<string, string>): string {
  const url = new URL(`${zohoAccountsBase(env, "us")}/oauth/v2/auth`);
  const query: Record<string, string> = { client_id: clientId, response_type: "code", access_type: "offline", prompt: "consent", ...params };
  if (params.scope !== undefined) query.scope = normaliseZohoScopes(params.scope).join(",");
  url.search = new URLSearchParams(query).toString();
  return url.toString();
}

type ZohoTokenAnswer = TokenResponse & { error?: string; error_description?: string; api_domain?: string };

/** Posts to the data centre's token endpoint. Zoho reports a refusal with HTTP 200 and an `error` field, so both are checked. */
async function tokenRequest(env: Env, dc: ZohoDc, client: ZohoClientCredentials, form: Record<string, string>): Promise<TokenResponse> {
  const res = await providerFetch(env, `${zohoAccountsBase(env, dc)}/oauth/v2/token`, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: client.clientId, client_secret: client.clientSecret, ...form }),
  });
  const data = (await res.json().catch(() => ({}))) as ZohoTokenAnswer;
  if (!res.ok || data.error) {
    // Zoho's throttle answer for token calls (10 in 10 minutes) carries a sentence rather than a code.
    const limited = /too many requests/i.test(`${data.error ?? ""} ${data.error_description ?? ""}`);
    const code = limited ? "rate_limited" : (data.error || "token_error").replace(/\s+/g, "_").toLowerCase();
    throw new ZohoAuthError(limited ? "Zoho refused the token request: too many token requests, try again in a few minutes" : `Zoho token endpoint refused the request (${code})`, code);
  }
  if (typeof data.access_token !== "string" || !data.access_token) throw new ZohoAuthError("Zoho sent no access token", "token_error");
  const expires = Number(data.expires_in);
  return {
    access_token: data.access_token,
    expires_in: Number.isFinite(expires) && expires > 0 ? expires : 3600,
    ...(data.refresh_token ? { refresh_token: data.refresh_token } : {}),
    ...(data.scope !== undefined ? { scope: normaliseZohoScopes(data.scope).join(" ") } : {}),
  };
}

/** `dc` is the data centre from the callback's `location`, never its `accounts-server`. */
export const exchangeZohoCode = (env: Env, client: ZohoClientCredentials, dc: ZohoDc, code: string, redirectUri: string) =>
  tokenRequest(env, dc, client, { grant_type: "authorization_code", code, redirect_uri: redirectUri });

// Zoho does not rotate refresh tokens: a refresh answers with an access token only.
export const refreshZohoToken = (env: Env, client: ZohoClientCredentials, dc: ZohoDc, refreshToken: string) =>
  tokenRequest(env, dc, client, { grant_type: "refresh_token", refresh_token: refreshToken });

// Zoho's docs name two revoke paths; neither was tried live, so both are, in turn.
const REVOKE_PATHS = ["/oauth/v2/token/revoke", "/oauth/v2/revoke/token"];

/** Revokes a refresh token on its data centre. Resolves false when neither path accepted it; never throws for a refusal. */
export async function revokeZohoToken(env: Env, dc: ZohoDc, refreshToken: string): Promise<boolean> {
  for (const path of REVOKE_PATHS) {
    try {
      const res = await providerFetch(env, `${zohoAccountsBase(env, dc)}${path}`, {
        method: "POST",
        headers: { "content-type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams({ token: refreshToken }),
      });
      const data = (await res.json().catch(() => ({}))) as { error?: string; status?: unknown };
      if (res.ok && !data.error) return true;
    } catch {
      // A network failure on one path still lets the other be tried.
    }
  }
  return false;
}

/** System folder ids of a Zoho mailbox. `archive` is absent for a mailbox that has no Archive folder. */
export interface ZohoFolders {
  inbox: string;
  drafts: string;
  sent: string;
  spam: string;
  trash: string;
  archive?: string;
}

/** What the Hub keeps in `accounts.meta` for a Zoho account, filled when it is linked. */
export interface ZohoMeta {
  dc: ZohoDc;
  accountId: string;
  folders: ZohoFolders;
}

export interface ZohoIdentity {
  // zoho:<dc>:<zuid>
  sub: string;
  email: string;
  zuid: string;
  accountId: string;
}

export const isZohoSub = (sub: string) => sub.startsWith("zoho:");

/** Unwraps Zoho Mail's `{ status, data }` envelope, or throws ZohoAuthError with `code` when the call was refused. */
async function mailGet<T>(env: Env, dc: ZohoDc, accessToken: string, path: string, code: string): Promise<T> {
  const res = await providerFetch(env, `${zohoMailBase(env, dc)}/api${path}`, { headers: { authorization: `Zoho-oauthtoken ${accessToken}`, accept: "application/json" } });
  const body = (await res.json().catch(() => ({}))) as { data?: T };
  if (!res.ok || body.data === undefined) throw new ZohoAuthError(`Zoho Mail answered ${res.status} for ${path.split("/").slice(0, 2).join("/")}`, code);
  return body.data;
}

type ZohoAccountEntry = {
  type?: string;
  accountId?: string | number;
  zuid?: string | number;
  primaryEmailAddress?: string;
  mailboxAddress?: string;
  emailAddress?: { mailId?: string; isPrimary?: boolean }[];
};

// The token came straight from the data centre's token endpoint over TLS; GET /api/accounts says whose mailbox it opens.
/** Throws ZohoAuthError (no_identity) when Zoho refuses or lists no Zoho mail account with an address. */
export async function zohoIdentity(env: Env, dc: ZohoDc, accessToken: string): Promise<ZohoIdentity> {
  const list = await mailGet<ZohoAccountEntry[]>(env, dc, accessToken, "/accounts", "no_identity");
  const acct = Array.isArray(list) ? list.find((a) => a.type === "ZOHO_ACCOUNT") : undefined;
  const primary = acct?.emailAddress?.find((e) => e.isPrimary)?.mailId;
  const email = (acct?.primaryEmailAddress || primary || acct?.mailboxAddress || "").trim().toLowerCase();
  const zuid = acct?.zuid !== undefined ? String(acct.zuid) : "";
  const accountId = acct?.accountId !== undefined ? String(acct.accountId) : "";
  if (!/^\d+$/.test(zuid) || !/^\d+$/.test(accountId) || !/^[^@\s]+@[^@\s]+$/.test(email)) throw new ZohoAuthError("Zoho did not say which mailbox this is", "no_identity");
  return { sub: `zoho:${dc}:${zuid}`, email, zuid, accountId };
}

type ZohoFolderEntry = { folderId?: string | number; folderName?: string; folderType?: string };

const SYSTEM_TYPES: Record<keyof ZohoFolders, string> = { inbox: "Inbox", drafts: "Drafts", sent: "Sent", spam: "Spam", trash: "Trash", archive: "Archive" };

/**
 * Picks the system folders from Zoho's folder list. User folders also report folderType "Inbox", so a system folder is
 * one whose folderType equals its folderName; failing that, the only folder of that type. Returns null when one is missing.
 */
export function pickZohoFolders(list: ZohoFolderEntry[]): ZohoFolders | null {
  const found: Partial<ZohoFolders> = {};
  for (const [key, type] of Object.entries(SYSTEM_TYPES) as [keyof ZohoFolders, string][]) {
    const ofType = list.filter((f) => f.folderType === type && f.folderId !== undefined);
    const hit = ofType.find((f) => f.folderName === type) ?? (ofType.length === 1 ? ofType[0] : undefined);
    if (hit && /^\d+$/.test(String(hit.folderId))) found[key] = String(hit.folderId);
  }
  const { inbox, drafts, sent, spam, trash, archive } = found;
  if (!inbox || !drafts || !sent || !spam || !trash) return null;
  return { inbox, drafts, sent, spam, trash, ...(archive ? { archive } : {}) };
}

/** The mailbox's system folder ids, for `accounts.meta` at link time. Throws ZohoAuthError (no_folders) when they cannot be found. */
export async function zohoFolders(env: Env, dc: ZohoDc, accessToken: string, accountId: string): Promise<ZohoFolders> {
  const list = await mailGet<ZohoFolderEntry[]>(env, dc, accessToken, `/accounts/${encodeURIComponent(accountId)}/folders`, "no_folders");
  const folders = Array.isArray(list) ? pickZohoFolders(list) : null;
  if (!folders) throw new ZohoAuthError("Zoho did not list this mailbox's Inbox, Drafts, Sent, Spam and Trash folders", "no_folders");
  return folders;
}
