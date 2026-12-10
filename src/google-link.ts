import { randomToken } from "./crypto";
import { hubStub, missingSecrets, ownerEmails, publicOrigin, type Env } from "./env";
import { GoogleAuthError, authUrl, exchangeCode, identityFromIdToken } from "./google";
import { BASE_SCOPES, SCOPES } from "./tools";
import { clearCookie, cookies, openCookie, readSession, sealCookie, setCookie } from "./session";

const LINK_COOKIE = "__Host-link";
export const HINT_RE = /^[a-z0-9._+'-]+@[a-z0-9.-]+\.[a-z]{2,}$/i;
export const HINT_MAX = 254;

const redirect = (location: string, headers: Headers = new Headers()) => {
  headers.set("location", location);
  return new Response(null, { status: 302, headers });
};

export async function handleGoogleStart(request: Request, env: Env): Promise<Response> {
  const session = await readSession(env, request);
  if (!session || missingSecrets(env).length) return redirect("/");
  if (!ownerEmails(env).includes(session.email)) return new Response("Forbidden", { status: 403 });
  const nonce = randomToken();
  const cookie = await sealCookie(env, "link", { nonce, email: session.email, exp: Date.now() + 10 * 60_000 });
  const scopes = ["openid", "email", "profile", ...BASE_SCOPES, ...(new URL(request.url).searchParams.get("settings") === "1" ? [SCOPES.settings] : [])];
  const hint = new URL(request.url).searchParams.get("hint")?.trim() ?? "";
  return redirect(
    authUrl(env, {
      ...(hint.length <= HINT_MAX && HINT_RE.test(hint) ? { login_hint: hint } : {}),
      redirect_uri: `${publicOrigin(env, request)}/google/callback`,
      scope: scopes.join(" "),
      state: nonce,
      access_type: "offline",
      prompt: "consent select_account",
      include_granted_scopes: "true",
    }),
    new Headers({ "set-cookie": setCookie(LINK_COOKIE, cookie, 600) }),
  );
}

export async function handleGoogleCallback(request: Request, env: Env): Promise<Response> {
  const session = await readSession(env, request);
  if (session && !ownerEmails(env).includes(session.email)) return new Response("Forbidden", { status: 403 });
  const url = new URL(request.url);
  const saved = await openCookie<{ nonce: string; email: string; exp: number }>(env, "link", cookies(request)[LINK_COOKIE]);
  const headers = new Headers({ "set-cookie": clearCookie(LINK_COOKIE) });
  const back = (query: string) => redirect(`/?${query}`, headers);
  if (!session || !saved || saved.email !== session.email || saved.nonce !== url.searchParams.get("state")) return back("link_error=expired");
  const code = url.searchParams.get("code");
  if (url.searchParams.get("error") || !code) return back("link_error=cancelled");
  try {
    const tokens = await exchangeCode(env, code, `${publicOrigin(env, request)}/google/callback`);
    const identity = identityFromIdToken(env, tokens.id_token);
    const account = await hubStub(env).upsertAccount({
      sub: identity.sub,
      email: identity.email,
      refreshToken: tokens.refresh_token,
      scopes: (tokens.scope ?? "").split(" ").filter(Boolean),
      photoUrl: identity.picture,
    });
    return back(`linked=${encodeURIComponent(account.alias)}`);
  } catch (e) {
    return back(`link_error=${e instanceof GoogleAuthError ? encodeURIComponent(e.code) : "failed"}`);
  }
}
