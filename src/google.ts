import type { Env } from "./env";

export const DEFAULT_OAUTH_BASE = "https://oauth2.googleapis.com";
export const DEFAULT_AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth";

export class GoogleAuthError extends Error {
  constructor(
    message: string,
    readonly code: string,
  ) {
    super(message);
  }
}

export const oauthBase = (env: Env) => (env.GOOGLE_OAUTH_BASE || DEFAULT_OAUTH_BASE).replace(/\/$/, "");

export interface TokenResponse {
  access_token: string;
  expires_in: number;
  refresh_token?: string;
  scope?: string;
  id_token?: string;
}

export function authUrl(env: Env, params: Record<string, string>): string {
  const url = new URL(env.GOOGLE_AUTH_URL || DEFAULT_AUTH_URL);
  url.search = new URLSearchParams({ client_id: env.GOOGLE_CLIENT_ID ?? "", response_type: "code", ...params }).toString();
  return url.toString();
}

async function tokenRequest(env: Env, form: Record<string, string>): Promise<TokenResponse> {
  const res = await fetch(`${oauthBase(env)}/token`, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: env.GOOGLE_CLIENT_ID ?? "",
      client_secret: env.GOOGLE_CLIENT_SECRET ?? "",
      ...form,
    }),
  });
  const data = (await res.json().catch(() => ({}))) as TokenResponse & { error?: string; error_description?: string };
  if (!res.ok) throw new GoogleAuthError(data.error_description || data.error || `token endpoint ${res.status}`, data.error || "token_error");
  return data;
}

export const exchangeCode = (env: Env, code: string, redirectUri: string) =>
  tokenRequest(env, { grant_type: "authorization_code", code, redirect_uri: redirectUri });

export const refreshAccessToken = (env: Env, refreshToken: string) =>
  tokenRequest(env, { grant_type: "refresh_token", refresh_token: refreshToken });

export async function revokeToken(env: Env, token: string): Promise<boolean> {
  try {
    const res = await fetch(`${oauthBase(env)}/revoke`, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ token }),
    });
    return res.ok;
  } catch {
    return false;
  }
}

export interface Identity {
  sub: string;
  email: string;
  picture?: string;
}

// The id_token arrives straight from Google's token endpoint over TLS, so claims are checked, not the signature (OIDC Core 3.1.3.7).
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
  const picture = typeof claims.picture === "string" && /^https:\/\/[a-z0-9-]+\.googleusercontent\.com\//.test(claims.picture) ? claims.picture : undefined;
  return { sub: claims.sub, email: claims.email.toLowerCase(), ...(picture ? { picture } : {}) };
}
