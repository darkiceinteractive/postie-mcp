// Browser routes that link a Google account: /google/start sends the owner to Google and /google/callback stores the result (see index.ts).
// Only a signed-in owner may start or finish a link. A sealed 10 minute cookie holds the state value between the two steps.
// Tokens are exchanged in google.ts and the account is saved by the Hub. microsoft-link.ts is the same flow for Microsoft.

import { hasArea, hasService } from "./features";
import { randomToken } from "./crypto";
import { hubStub, missingSecrets, ownerEmails, publicOrigin, type Env } from "./env";
import { GoogleAuthError, authUrl, exchangeCode, identityFromIdToken } from "./google";
import { mergeScopes, requestedServices, serviceScopes } from "./providers";
import { BASE_SCOPES } from "./tools";
import { clearCookie, cookies, openCookie, readSession, sealCookie, setCookie } from "./session";

const LINK_COOKIE = "__Host-link";
// A login_hint is passed on to the provider only when it looks like an email address and is no longer than HINT_MAX. Shared with microsoft-link.ts.
export const HINT_RE = /^[a-z0-9._+'-]+@[a-z0-9.-]+\.[a-z]{2,}$/i;
export const HINT_MAX = 254;

const redirect = (location: string, headers: Headers = new Headers()) => {
  headers.set("location", location);
  return new Response(null, { status: 302, headers });
};

/** Redirects to Google's consent page. Answers 403 when the signed-in user is not an owner, and redirects to / when nobody is signed in. */
export async function handleGoogleStart(request: Request, env: Env): Promise<Response> {
  const session = await readSession(env, request);
  if (!session || missingSecrets(env).length) return redirect("/");
  if (!ownerEmails(env).includes(session.email)) return new Response("Forbidden", { status: 403 });
  const params = new URL(request.url).searchParams;
  // Service scopes are asked for only when the page names the service. With account=<sub> the request also repeats
  // everything that account already holds, so adding a service never drops a scope.
  const services = requestedServices(params);
  if (services.some(id => !hasService(env, id))) return new Response("Feature is not installed", { status: 403 });
  const target = params.get("account") ? await hubStub(env).linkScopes(params.get("account")!, "google", services) : null;
  // An Allow link for an account that is gone must not turn into adding a new one.
  if (params.get("account") && !target) return redirect("/?link_error=account_not_found");
  const scopes = mergeScopes(["openid", "email", "profile", ...(hasArea(env, "mail") ? BASE_SCOPES : [])], target ? target.scopes : serviceScopes("google", services));
  // The nonce goes to Google as `state` and into the sealed cookie. The callback needs both to match.
  const nonce = randomToken();
  const cookie = await sealCookie(env, "link", { nonce, email: session.email, ...(target ? { account: target.sub } : {}), exp: Date.now() + 10 * 60_000 });
  const hint = target ? target.email : (params.get("hint")?.trim() ?? "");
  return redirect(
    authUrl(env, {
      ...(hint.length <= HINT_MAX && HINT_RE.test(hint) ? { login_hint: hint } : {}),
      redirect_uri: `${publicOrigin(env, request)}/google/callback`,
      scope: scopes.join(" "),
      state: nonce,
      // offline access with forced consent, so Google returns a refresh token on every link.
      access_type: "offline",
      prompt: "consent select_account",
      include_granted_scopes: "true",
    }),
    new Headers({ "set-cookie": setCookie(LINK_COOKIE, cookie, 600) }),
  );
}

/** Finishes the link and always redirects back to / with `linked` or a `link_error` code. The link cookie is cleared on every path that redirects. */
export async function handleGoogleCallback(request: Request, env: Env): Promise<Response> {
  const session = await readSession(env, request);
  if (session && !ownerEmails(env).includes(session.email)) return new Response("Forbidden", { status: 403 });
  const url = new URL(request.url);
  const saved = await openCookie<{ nonce: string; email: string; account?: string; exp: number }>(env, "link", cookies(request)[LINK_COOKIE]);
  const headers = new Headers({ "set-cookie": clearCookie(LINK_COOKIE) });
  const back = (query: string) => redirect(`/?${query}`, headers);
  // The callback must carry the state sealed at the start, for the same signed-in owner. Otherwise it is treated as expired.
  if (!session || !saved || saved.email !== session.email || saved.nonce !== url.searchParams.get("state")) return back("link_error=expired");
  const code = url.searchParams.get("code");
  if (url.searchParams.get("error") || !code) return back("link_error=cancelled");
  try {
    const tokens = await exchangeCode(env, code, `${publicOrigin(env, request)}/google/callback`);
    const identity = identityFromIdToken(env, tokens.id_token);
    // The tokens are not revoked: the other identity may be a linked account whose grant a revoke would end.
    if (saved.account && identity.sub !== saved.account) return back("link_error=wrong_account");
    const input = {
      sub: identity.sub,
      email: identity.email,
      chatEligible: identity.workspace,
      refreshToken: tokens.refresh_token,
      scopes: (tokens.scope ?? "").split(" ").filter(Boolean),
      photoUrl: identity.picture,
    };
    const account = saved.account ? await hubStub(env).updateAccount(input) : await hubStub(env).upsertAccount(input);
    if (!account) return back("link_error=account_not_found");
    return back(`linked=${encodeURIComponent(account.alias)}`);
  } catch (e) {
    return back(`link_error=${e instanceof GoogleAuthError ? encodeURIComponent(e.code) : "failed"}`);
  }
}
