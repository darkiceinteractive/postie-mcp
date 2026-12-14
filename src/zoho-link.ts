// Browser routes that link a Zoho account: /zoho/start sends the owner to Zoho and /zoho/callback stores the result (see index.ts).
// The same flow as microsoft-link.ts: only a signed-in owner may start or finish a link, and a sealed 10 minute cookie holds
// the state value and the scopes asked for. The token exchange is done by the Hub (linkZoho), because the client secret may be
// the one the owner saved on the page. Consent is always on the us accounts server; Zoho names the account's data centre in
// the callback's `location`, which the Hub maps through ZOHO_DCS. The callback's `accounts-server` is never read.

import { hasArea, hasService } from "./features";
import { randomToken } from "./crypto";
import { hubStub, missingSecrets, ownerEmails, publicOrigin, type Env } from "./env";
import { SERVICE_IDS, mergeScopes, requestedServices, serviceScopes } from "./providers";
import { type CookiePurpose, clearCookie, cookies, openCookie, readSession, sealCookie, setCookie } from "./session";
import { ZOHO_BASE_SCOPES, zohoAuthUrl } from "./zoho";

const LINK_COOKIE = "__Host-zoholink";
// Its own purpose, so a Microsoft link cookie cannot stand in for this one. CookiePurpose in session.ts does not list it yet.
const PURPOSE = "zoholink" as unknown as CookiePurpose;

/** Scopes asked for when linking. `optional` holds every service's Zoho scopes; each is added only when the page names its service. */
export const ZOHO_LINK_SCOPES = { required: ZOHO_BASE_SCOPES, optional: serviceScopes("zoho", SERVICE_IDS) };

const redirect = (location: string, headers: Headers = new Headers()) => {
  headers.set("location", location);
  return new Response(null, { status: 302, headers });
};

/** Redirects to Zoho's consent page. Redirects to / with link_error when the Zoho app is not set up. */
export async function handleZohoStart(request: Request, env: Env): Promise<Response> {
  const session = await readSession(env, request);
  if (!session || missingSecrets(env).length) return redirect("/");
  if (!ownerEmails(env).includes(session.email)) return new Response("Forbidden", { status: 403 });
  const state = await hubStub(env).zohoState();
  if (!state.configured) return redirect("/?link_error=zoho_not_set_up");
  const params = new URL(request.url).searchParams;
  // As in microsoft-link.ts: with account=<sub> the request repeats everything that account already holds, plus the named services.
  const services = requestedServices(params);
  if (services.some(id => !hasService(env, id))) return new Response("Feature is not installed", { status: 403 });
  const target = params.get("account") ? await hubStub(env).linkScopes(params.get("account")!, "zoho", services) : null;
  if (params.get("account") && !target) return redirect("/?link_error=account_not_found");
  const scopes = mergeScopes(hasArea(env, "mail") ? ZOHO_LINK_SCOPES.required : ["ZohoMail.accounts.READ", "ZohoMail.folders.READ"], target ? target.scopes : serviceScopes("zoho", services));
  // The nonce goes to Zoho as `state` and into the sealed cookie. The callback needs both to match.
  const nonce = randomToken();
  const cookie = await sealCookie(env, PURPOSE, { nonce, email: session.email, scopes, ...(target ? { account: target.sub } : {}), exp: Date.now() + 10 * 60_000 });
  return redirect(
    zohoAuthUrl(env, state.clientId, {
      redirect_uri: `${publicOrigin(env, request)}/zoho/callback`,
      scope: scopes.join(" "),
      state: nonce,
    }),
    new Headers({ "set-cookie": setCookie(LINK_COOKIE, cookie, 600) }),
  );
}

/** Finishes the link and always redirects back to / with `linked` or a `link_error` code. The link cookie is cleared on every path that redirects. */
export async function handleZohoCallback(request: Request, env: Env): Promise<Response> {
  const session = await readSession(env, request);
  if (session && !ownerEmails(env).includes(session.email)) return new Response("Forbidden", { status: 403 });
  const url = new URL(request.url);
  const saved = await openCookie<{ nonce: string; email: string; scopes: string[]; account?: string; exp: number }>(env, PURPOSE, cookies(request)[LINK_COOKIE]);
  const headers = new Headers({ "set-cookie": clearCookie(LINK_COOKIE) });
  const back = (query: string) => redirect(`/?${query}`, headers);
  // The callback must carry the state sealed at the start, for the same signed-in owner. Otherwise it is treated as expired.
  if (!session || !saved || saved.email !== session.email || saved.nonce !== url.searchParams.get("state")) return back("link_error=expired");
  const code = url.searchParams.get("code");
  if (url.searchParams.get("error") || !code) return back("link_error=cancelled");
  const result = await hubStub(env).linkZoho(code, `${publicOrigin(env, request)}/zoho/callback`, saved.scopes, url.searchParams.get("location") ?? "", saved.account);
  if ("error" in result) return back(`link_error=${encodeURIComponent(result.error)}`);
  return back(`linked=${encodeURIComponent(result.account.alias)}`);
}
