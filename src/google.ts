import { providerFetch } from "./provider-fetch";
// Google OAuth: the consent URL, token exchange, refresh and revoke, and reading who signed in from the id_token.
// The base URLs can be overridden through env so the tests can use the fake Google (test/fake-google.ts).
// google-link.ts runs the browser flow; TokenCache in gmail.ts calls refreshAccessToken.

import type { Env } from "./env";

export const DEFAULT_OAUTH_BASE = "https://oauth2.googleapis.com";
export const DEFAULT_AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth";

/** `code` is Google's error code (for example invalid_grant) or one of this file's own codes such as no_identity. */
export class GoogleAuthError extends Error {
  constructor(
    message: string,
    readonly code: string,
  ) {
    super(message);
  }
}

/** Base URL of Google's token and revoke endpoints. Env can override it (tests); a trailing slash is removed. */
export const oauthBase = (env: Env) => (env.GOOGLE_OAUTH_BASE || DEFAULT_OAUTH_BASE).replace(/\/$/, "");

/** The fields of Google's token reply that Postie reads. refresh_token is not always present. */
export interface TokenResponse {
  access_token: string;
  expires_in: number;
  refresh_token?: string;
  scope?: string;
  id_token?: string;
}

/** Builds the consent URL. The caller supplies redirect_uri, scope, state and the other parameters. */
export function authUrl(env: Env, params: Record<string, string>): string {
  const url = new URL(env.GOOGLE_AUTH_URL || DEFAULT_AUTH_URL);
  url.search = new URLSearchParams({ client_id: env.GOOGLE_CLIENT_ID ?? "", response_type: "code", ...params }).toString();
  return url.toString();
}

/** Posts to the token endpoint. A refusal throws GoogleAuthError carrying Google's error code. */
async function tokenRequest(env: Env, form: Record<string, string>): Promise<TokenResponse> {
  const res = await providerFetch(env, `${oauthBase(env)}/token`, {
    method: "POST",
    redirect: "manual",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: env.GOOGLE_CLIENT_ID ?? "",
      client_secret: env.GOOGLE_CLIENT_SECRET ?? "",
      ...form,
    }),
  });
  const data = (await res.json().catch((error: unknown) => {
    if (error instanceof SyntaxError) return null;
    throw error;
  })) as (TokenResponse & { error?: string; error_description?: string }) | null;
  // A 5xx is an outage at Google whatever code it carries, so it never counts as an answer about the grant or the app.
  if (!res.ok) throw new GoogleAuthError(data?.error_description || data?.error || `token endpoint ${res.status}`, (res.status < 500 && data?.error) || "token_error");
  if (!data || typeof data.access_token !== "string" || !data.access_token.trim() || !Number.isFinite(data.expires_in) || data.expires_in <= 0) {
    throw new GoogleAuthError("Invalid Google token response", "token_error");
  }
  return data;
}

export const exchangeCode = (env: Env, code: string, redirectUri: string) =>
  tokenRequest(env, { grant_type: "authorization_code", code, redirect_uri: redirectUri });

/** A refused grant throws GoogleAuthError with code invalid_grant, which TokenCache turns into ReauthRequired. */
export const refreshAccessToken = (env: Env, refreshToken: string) =>
  tokenRequest(env, { grant_type: "refresh_token", refresh_token: refreshToken });

/** What tools and the page say about a failed refresh. It gives Google's code, never its description. */
export function tokenErrorText(e: GoogleAuthError): string {
  if (e.code === "token_error") return "Google's token endpoint did not give a usable answer (token_error). Try again in a few minutes.";
  return `Google token endpoint refused the request (${e.code})${e.code === "invalid_client" ? ". Check the Google client ID and secret." : ""}`;
}

/** Best effort: returns false on any failure instead of throwing. */
export async function revokeToken(env: Env, token: string): Promise<boolean> {
  try {
    const res = await providerFetch(env, `${oauthBase(env)}/revoke`, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ token }),
    });
    return res.ok;
  } catch {
    return false;
  }
}

/** Who signed in. `sub` is Google's stable user id; `email` is lowercased. */
export interface Identity {
  sub: string;
  email: string;
  picture?: string;
  workspace: boolean;
}

// The id_token arrives straight from Google's token endpoint over TLS, so claims are checked, not the signature (OIDC Core 3.1.3.7).
/** Returns the signed-in Google identity or throws GoogleAuthError (no_identity, bad_identity or unverified_email). */
export function identityFromIdToken(env: Env, idToken: string | undefined): Identity {
  if (!idToken) throw new GoogleAuthError("no id_token returned", "no_identity");
  const part = idToken.split(".")[1];
  if (!part) throw new GoogleAuthError("malformed id_token", "no_identity");
  let claims: Record<string, unknown>;
  try {
    claims = JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(part.replace(/-/g, "+").replace(/_/g, "/")), (c) => c.charCodeAt(0))));
  } catch {
    throw new GoogleAuthError("malformed id_token", "no_identity");
  }
  const iss = claims.iss;
  if (iss !== "https://accounts.google.com" && iss !== "accounts.google.com") throw new GoogleAuthError("wrong issuer", "bad_identity");
  if (claims.aud !== env.GOOGLE_CLIENT_ID) throw new GoogleAuthError("wrong audience", "bad_identity");
  if (typeof claims.exp !== "number" || claims.exp * 1000 < Date.now()) throw new GoogleAuthError("id_token expired", "bad_identity");
  if (claims.email_verified !== true) throw new GoogleAuthError("email not verified", "unverified_email");
  if (typeof claims.sub !== "string" || typeof claims.email !== "string") throw new GoogleAuthError("missing identity", "no_identity");
  // Only an https picture hosted on googleusercontent.com is kept; any other value is dropped.
  const picture = typeof claims.picture === "string" && /^https:\/\/[a-z0-9-]+\.googleusercontent\.com\//.test(claims.picture) ? claims.picture : undefined;
  return { sub: claims.sub, email: claims.email.toLowerCase(), workspace: typeof claims.hd === "string" && claims.hd.length > 0, ...(picture ? { picture } : {}) };
}
