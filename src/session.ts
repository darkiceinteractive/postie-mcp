import { signValue, toB64Url, verifySigned, fromB64 } from "./crypto";
import type { Env } from "./env";
import { publicOrigin } from "./env";

export const SESSION_COOKIE = "__Host-session";
const SESSION_SECONDS = 7 * 24 * 3600;

export interface Session {
  email: string;
  exp: number;
}

export function cookies(request: Request): Record<string, string> {
  const out: Record<string, string> = {};
  for (const part of (request.headers.get("cookie") ?? "").split(/;\s*/)) {
    const i = part.indexOf("=");
    if (i > 0) out[part.slice(0, i)] = part.slice(i + 1);
  }
  return out;
}

export function setCookie(name: string, value: string, maxAge: number): string {
  return `${name}=${value}; Max-Age=${maxAge}; Path=/; Secure; HttpOnly; SameSite=Lax`;
}

export const clearCookie = (name: string) => setCookie(name, "", 0);

export type CookiePurpose = "session" | "ui-login" | "link" | "mslink";

// The purpose is signed into the payload so one cookie type cannot be replayed as another.
export async function sealCookie(env: Env, purpose: CookiePurpose, payload: object): Promise<string> {
  return signValue(env.TOKEN_KEY, toB64Url(new TextEncoder().encode(JSON.stringify({ ...payload, purpose }))));
}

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

export async function startSession(env: Env, email: string): Promise<string> {
  const value = await sealCookie(env, "session", { email, exp: Date.now() + SESSION_SECONDS * 1000 } satisfies Session);
  return setCookie(SESSION_COOKIE, value, SESSION_SECONDS);
}

export function readSession(env: Env, request: Request): Promise<Session | null> {
  return openCookie<Session>(env, "session", cookies(request)[SESSION_COOKIE]);
}

export function originAllowed(env: Env, request: Request): boolean {
  if (request.method === "GET" || request.method === "HEAD") return true;
  const origin = request.headers.get("origin");
  return origin !== null && origin === publicOrigin(env, request);
}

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

export function page(title: string, body: string, status = 200): Response {
  const esc = (s: string) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
  return withSecurityHeaders(
    new Response(
      `<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(title)}</title><link rel="icon" href="/icons/postie.svg" type="image/svg+xml"><link rel="stylesheet" href="/style.css"><main class="narrow"><h1>${esc(title)}</h1>${body}</main></html>`,
      { status, headers: { "content-type": "text/html; charset=utf-8", "cache-control": "no-store" } },
    ),
  );
}

export const escapeHtml = (s: string) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
