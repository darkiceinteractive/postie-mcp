// Browser routes that link a Microsoft account: /microsoft/start sends the owner to Microsoft and /microsoft/callback stores the result (see index.ts).
// Only a signed-in owner may start or finish a link. A sealed 10 minute cookie holds the state value and the scopes asked for.
// The token exchange is done by the Hub (linkMicrosoft), because the app's client secret may be the one the owner saved on the page.
// google-link.ts is the same flow for Google.

import { randomToken } from "./crypto";
import { hubStub, missingSecrets, ownerEmails, publicOrigin, type Env } from "./env";
import { HINT_MAX, HINT_RE } from "./google-link";
import { MS_BASE_SCOPES, MS_SCOPES, MS_SIGN_IN_SCOPES, microsoftAuthUrl } from "./microsoft";
import { clearCookie, cookies, openCookie, readSession, sealCookie, setCookie } from "./session";

const LINK_COOKIE = "__Host-mslink";

/** Scopes asked for when linking. `optional` is added only when the page sends settings=1. */
export const MS_LINK_SCOPES = { required: [...MS_SIGN_IN_SCOPES, ...MS_BASE_SCOPES], optional: [MS_SCOPES.settingsWrite] };

const redirect = (location: string, headers: Headers = new Headers()) => {
  headers.set("location", location);
  return new Response(null, { status: 302, headers });
};

/** Redirects to Microsoft's consent page. Redirects to / with link_error when the Microsoft app is not set up. */
export async function handleMicrosoftStart(request: Request, env: Env): Promise<Response> {
  const session = await readSession(env, request);
  if (!session || missingSecrets(env).length) return redirect("/");
  if (!ownerEmails(env).includes(session.email)) return new Response("Forbidden", { status: 403 });
  const state = await hubStub(env).microsoftState();
  if (!state.configured) return redirect("/?link_error=microsoft_not_set_up");
  const url = new URL(request.url);
  const scopes = [...MS_LINK_SCOPES.required, ...(url.searchParams.get("settings") === "1" ? MS_LINK_SCOPES.optional : [])];
  // The nonce goes to Microsoft as `state` and into the sealed cookie. The callback needs both to match.
  const nonce = randomToken();
  const cookie = await sealCookie(env, "mslink", { nonce, email: session.email, scopes, exp: Date.now() + 10 * 60_000 });
  const hint = url.searchParams.get("hint")?.trim() ?? "";
  return redirect(
    microsoftAuthUrl(env, state.clientId, {
      ...(hint.length <= HINT_MAX && HINT_RE.test(hint) ? { login_hint: hint } : {}),
      redirect_uri: `${publicOrigin(env, request)}/microsoft/callback`,
      scope: scopes.join(" "),
      state: nonce,
      prompt: "select_account",
    }),
    new Headers({ "set-cookie": setCookie(LINK_COOKIE, cookie, 600) }),
  );
}

/** Finishes the link and always redirects back to / with `linked` or a `link_error` code. The link cookie is cleared on every path that redirects. */
export async function handleMicrosoftCallback(request: Request, env: Env): Promise<Response> {
  const session = await readSession(env, request);
  if (session && !ownerEmails(env).includes(session.email)) return new Response("Forbidden", { status: 403 });
  const url = new URL(request.url);
  const saved = await openCookie<{ nonce: string; email: string; scopes: string[]; exp: number }>(env, "mslink", cookies(request)[LINK_COOKIE]);
  const headers = new Headers({ "set-cookie": clearCookie(LINK_COOKIE) });
  const back = (query: string) => redirect(`/?${query}`, headers);
  // The callback must carry the state sealed at the start, for the same signed-in owner. Otherwise it is treated as expired.
  if (!session || !saved || saved.email !== session.email || saved.nonce !== url.searchParams.get("state")) return back("link_error=expired");
  const code = url.searchParams.get("code");
  if (url.searchParams.get("error") || !code) return back("link_error=cancelled");
  // The scopes sealed at the start are passed on, so the exchange asks for exactly what the consent page showed.
  const result = await hubStub(env).linkMicrosoft(code, `${publicOrigin(env, request)}/microsoft/callback`, saved.scopes);
  if ("error" in result) return back(`link_error=${encodeURIComponent(result.error)}`);
  return back(`linked=${encodeURIComponent(result.account.alias)}`);
}
