// Cookies and small page helpers shared by authorize.ts, api.ts and the link handlers. The owner session is a signed cookie, not server state.
// Signing lives in crypto.ts. Cookies are signed, not encrypted, so never put a secret in a payload.
import { signValue, toB64Url, verifySigned, fromB64 } from "./crypto";
import type { Env } from "./env";
import { publicOrigin } from "./env";

/** The __Host- prefix makes browsers accept the cookie only over https, with Path=/ and no Domain. */
export const SESSION_COOKIE = "__Host-session";
const SESSION_SECONDS = 7 * 24 * 3600;

/** Session cookie contents. `exp` is in epoch milliseconds. */
export interface Session {
  email: string;
  exp: number;
}

/** Parses the Cookie header into a name to value map. Values are left as sent. */
export function cookies(request: Request): Record<string, string> {
  const out: Record<string, string> = {};
  for (const part of (request.headers.get("cookie") ?? "").split(/;\s*/)) {
    const i = part.indexOf("=");
    if (i > 0) out[part.slice(0, i)] = part.slice(i + 1);
  }
  return out;
}

/** Builds a Set-Cookie value with Secure, HttpOnly, SameSite=Lax and Path=/, which the __Host- cookies require. */
export function setCookie(name: string, value: string, maxAge: number): string {
  return `${name}=${value}; Max-Age=${maxAge}; Path=/; Secure; HttpOnly; SameSite=Lax`;
}

export const clearCookie = (name: string) => setCookie(name, "", 0);

/** Which flow a signed cookie belongs to: owner session, accounts-page sign-in, Google link, Microsoft link. */
export type CookiePurpose = "session" | "ui-login" | "link" | "mslink";

// The purpose is signed into the payload so one cookie type cannot be replayed as another.
export async function sealCookie(env: Env, purpose: CookiePurpose, payload: object): Promise<string> {
  return signValue(env.TOKEN_KEY, toB64Url(new TextEncoder().encode(JSON.stringify({ ...payload, purpose }))));
}

/** Returns the payload only if the signature verifies, the purpose matches and `exp` is still in the future. Any failure gives null. */
export async function openCookie<T extends { exp: number }>(env: Env, purpose: CookiePurpose, value: string | undefined): Promise<T | null> {
  if (!value) return null;
  const inner = await verifySigned(env.TOKEN_KEY, value);
  if (!inner) return null;
  try {
    const data = JSON.parse(new TextDecoder().decode(fromB64(inner))) as T & { purpose?: string };
    return data.purpose === purpose && data.exp > Date.now() ? data : null;
  } catch {
    return null;
  }
}

/** Returns a Set-Cookie value for a seven day owner session. It does not check the owner list; the caller must. */
export async function startSession(env: Env, email: string): Promise<string> {
  const value = await sealCookie(env, "session", { email, exp: Date.now() + SESSION_SECONDS * 1000 } satisfies Session);
  return setCookie(SESSION_COOKIE, value, SESSION_SECONDS);
}

/** Reads the session cookie. It does not check the owner list, so callers must (api.ts does). */
export function readSession(env: Env, request: Request): Promise<Session | null> {
  return openCookie<Session>(env, "session", cookies(request)[SESSION_COOKIE]);
}

/** Cross-site request check: GET and HEAD pass; any other method needs an Origin header equal to the public origin. */
export function originAllowed(env: Env, request: Request): boolean {
  if (request.method === "GET" || request.method === "HEAD") return true;
  const origin = request.headers.get("origin");
  return origin !== null && origin === publicOrigin(env, request);
}

/** Returns a copy with a strict Content Security Policy (no inline script or style), nosniff, no referrer, no framing and HSTS. */
export function withSecurityHeaders(response: Response): Response {
  const out = new Response(response.body, response);
  out.headers.set(
    "content-security-policy",
    "default-src 'none'; script-src 'self'; style-src 'self'; connect-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'self'; frame-ancestors 'none'",
  );
  out.headers.set("x-content-type-options", "nosniff");
  out.headers.set("referrer-policy", "no-referrer");
  out.headers.set("x-frame-options", "DENY");
  out.headers.set("strict-transport-security", "max-age=31536000");
  return out;
}

/** Renders a small HTML page with the security headers. The title is escaped; `body` is trusted HTML, so callers must escape anything user-influenced. */
// prefs: false for a page whose policy allows no script (consent). It then follows the system theme.
export function page(title: string, body: string, status = 200, prefs = true): Response {
  const esc = (s: string) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
  return withSecurityHeaders(
    new Response(
      `<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(title)}</title><link rel="icon" href="/icons/postie.svg" type="image/svg+xml"><link rel="stylesheet" href="/style.css">${prefs ? '<script src="/prefs.js"></script>' : ""}<main class="narrow"><h1>${esc(title)}</h1>${body}</main></html>`,
      { status, headers: { "content-type": "text/html; charset=utf-8", "cache-control": "no-store" } },
    ),
  );
}

/** Escapes & < > " and ' as numeric character references. */
export const escapeHtml = (s: string) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
