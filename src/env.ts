// Types for the Worker's bindings and secrets, plus small helpers every other file uses: owner list, public origin, the Hub stub, the subrequest budget.
// No state here. The four REQUIRED_SECRETS may come from Worker env or from the setup page (setup.ts fills the gaps).
import type { OAuthHelpers } from "@cloudflare/workers-oauth-provider";
import type { Hub } from "./hub";

/** Bindings and variables. Optional ones may be unset. The *_BASE and GOOGLE_AUTH_URL values override provider endpoints; tests point them at the fakes. */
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
  GOOGLE_API_BASE?: string;
  CHAT_API_BASE?: string;
  GOOGLE_OAUTH_BASE?: string;
  GOOGLE_AUTH_URL?: string;
  MICROSOFT_CLIENT_ID?: string;
  MICROSOFT_CLIENT_SECRET?: string;
  MICROSOFT_LOGIN_BASE?: string;
  GRAPH_API_BASE?: string;
  ZOHO_CLIENT_ID?: string;
  ZOHO_CLIENT_SECRET?: string;
  ZOHO_ACCOUNTS_BASE?: string;
  ZOHO_MAIL_BASE?: string;
  SUBREQUEST_BUDGET?: string | number;
  DEMO_MODE?: string;
  POSTIE_AREAS?: string;
  CALENDAR_PUSH?: string;
}

// The Workers Free plan allows 50 subrequests per request; stay under it by default, leaving
// headroom for the Worker's own internal calls.
export const DEFAULT_SUBREQUEST_BUDGET = 36;
// 3 calls (list, one thread, one token refresh) for each of the 10 accounts a fan-out may use.
export const MIN_SUBREQUEST_BUDGET = 30;

/** Provider calls one request may spend: SUBREQUEST_BUDGET (number or numeric string) clamped to 30..5000. Anything else gives the default. */
export function subrequestBudget(env: Env): number {
  const raw = env.SUBREQUEST_BUDGET;
  const n = typeof raw === "number" ? raw : typeof raw === "string" && raw.trim() !== "" ? Number(raw) : NaN;
  if (!Number.isFinite(n)) return DEFAULT_SUBREQUEST_BUDGET;
  return Math.min(5000, Math.max(MIN_SUBREQUEST_BUDGET, Math.floor(n)));
}

/** Without all four the server cannot sign anyone in; authorize.ts shows "Setup needed" or sends the owner to the setup page. */
export const REQUIRED_SECRETS = ["OWNER_EMAILS", "TOKEN_KEY", "GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET"] as const;

export function missingSecrets(env: Env): string[] {
  return REQUIRED_SECRETS.filter((name) => !env[name]);
}

/** Lowercased addresses from OWNER_EMAILS (comma separated). An empty list means nobody is an owner. */
export function ownerEmails(env: Env): string[] {
  return (env.OWNER_EMAILS ?? "")
    .split(",")
    .map((e) => e.trim().toLowerCase())
    .filter(Boolean);
}

/** Origin used in links and redirects. PUBLIC_URL wins; without it the origin comes from the request, which a caller can influence. */
export function publicOrigin(env: Env, request: Request): string {
  return new URL(env.PUBLIC_URL || request.url).origin;
}

/** The one Hub. Every caller uses the same name, so account and setup state lives in a single Durable Object. OAuth sign-in state for MCP clients is in OAUTH_KV. */
export function hubStub(env: Env) {
  return env.HUB.get(env.HUB.idFromName("hub"));
}
