import type { OAuthHelpers } from "@cloudflare/workers-oauth-provider";
import type { Hub } from "./hub";

export interface Env {
  OAUTH_KV: KVNamespace;
  OAUTH_PROVIDER: OAuthHelpers;
  HUB: DurableObjectNamespace<Hub>;
  ASSETS: Fetcher;
  OWNER_EMAILS?: string;
  TOKEN_KEY?: string;
  GOOGLE_CLIENT_ID?: string;
  GOOGLE_CLIENT_SECRET?: string;
  SETUP_CODE?: string;
  PUBLIC_URL?: string;
  GMAIL_API_BASE?: string;
  GOOGLE_OAUTH_BASE?: string;
  GOOGLE_AUTH_URL?: string;
  MICROSOFT_CLIENT_ID?: string;
  MICROSOFT_CLIENT_SECRET?: string;
  MICROSOFT_LOGIN_BASE?: string;
  GRAPH_API_BASE?: string;
  SUBREQUEST_BUDGET?: string | number;
}

// The Workers Free plan allows 50 subrequests per request; stay under it by default, leaving
// headroom for the Worker's own internal calls.
export const DEFAULT_SUBREQUEST_BUDGET = 36;
// 3 calls (list, one thread, one token refresh) for each of the 10 accounts a fan-out may use.
export const MIN_SUBREQUEST_BUDGET = 30;

export function subrequestBudget(env: Env): number {
  const raw = env.SUBREQUEST_BUDGET;
  const n = typeof raw === "number" ? raw : typeof raw === "string" && raw.trim() !== "" ? Number(raw) : NaN;
  if (!Number.isFinite(n)) return DEFAULT_SUBREQUEST_BUDGET;
  return Math.min(5000, Math.max(MIN_SUBREQUEST_BUDGET, Math.floor(n)));
}

export const REQUIRED_SECRETS = ["OWNER_EMAILS", "TOKEN_KEY", "GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET"] as const;

export function missingSecrets(env: Env): string[] {
  return REQUIRED_SECRETS.filter((name) => !env[name]);
}

export function ownerEmails(env: Env): string[] {
  return (env.OWNER_EMAILS ?? "")
    .split(",")
    .map((e) => e.trim().toLowerCase())
    .filter(Boolean);
}

export function publicOrigin(env: Env, request: Request): string {
  return new URL(env.PUBLIC_URL || request.url).origin;
}

export function hubStub(env: Env) {
  return env.HUB.get(env.HUB.idFromName("hub"));
}
