// Owner sign-in. Two flows share /login/callback: an MCP client authorising through the OAuth provider (/authorize), and the accounts page signing in directly (/login).
// Both prove identity with Google (google.ts) and allow only addresses in OWNER_EMAILS. The first owner sign-in marks the server claimed in the Hub.
// Tokens for MCP clients are issued by the OAuth provider library; this file runs the consent and upstream steps.
import { AuthorizationError, CimdFetchError, authorizationErrorRedirect, type ConsentDescription } from "@cloudflare/workers-oauth-provider";
import { randomToken, tokenKeyOk } from "./crypto";
import { installedAreas } from "./features";
import { hubStub, missingSecrets, ownerEmails, publicOrigin, type Env } from "./env";
import { setupState } from "./setup";
import { GoogleAuthError, authUrl, exchangeCode, identityFromIdToken } from "./google";
import { clearCookie, cookies, escapeHtml, openCookie, page, sealCookie, setCookie, startSession, withSecurityHeaders } from "./session";

// A Google `state` starting with this belongs to the accounts-page sign-in; any other value is an OAuth provider flow.
const UI_STATE_PREFIX = "ui~";
const UI_LOGIN_COOKIE = "__Host-ui-login";
/** The only scope an MCP client is granted. */
export const MCP_SCOPE = "mcp";

const redirect = (location: string, headers: Headers = new Headers()) => {
  headers.set("location", location);
  return new Response(null, { status: 302, headers });
};

// Consent page body. Every value the client supplied is escaped, and the page says whether the client's name is verified.
function consentPage(d: ConsentDescription, handle: string, env: Env): string {
  const areas = installedAreas(env);
  const events = areas.some(area => area.id === "mail" || area.id === "calendar");
  const origin = d.clientDomain
    ? `Published by <strong>${escapeHtml(d.clientDomain)}</strong>.`
    : "This app registered itself, so its name is not verified.";
  return `<p><strong>${escapeHtml(d.clientName)}</strong> wants access to Postie.</p>
<p><strong>Currently installed</strong> ${escapeHtml(areas.map(area => area.label).join(", ") || "None")}</p>
<p>Approval applies to all connector addresses on this server. The app can read and change data across linked accounts as allowed by their permissions and switches, including access you enable later.</p>
${events ? "<p>The app can also subscribe to notifications by webhook for permitted accounts.</p>" : ""}
<p>${origin} Access will be sent to <strong>${escapeHtml(d.redirectHost)}</strong>.</p>
${d.redirectIsLoopback ? "<p><strong>This sends access to an app on your computer.</strong> Continue only if you just started signing in from it.</p>" : ""}
<p>Next you will sign in with Google to prove you are the owner. Nothing is shared with the app until you do.</p>
<form method="post"><input type="hidden" name="handle" value="${escapeHtml(handle)}">
<button name="decision" value="approve">Allow</button> <button name="decision" value="deny" class="secondary">Deny</button></form>`;
}

// Shows OAuth library errors to the user. Anything unexpected is rethrown.
function errorPage(e: unknown): Response {
  if (e instanceof AuthorizationError) return page("Cannot continue", `<p>${escapeHtml(e.description)}</p>`, 400);
  if (e instanceof CimdFetchError) return page("Cannot continue", "<p>This app could not be verified.</p>", 400);
  throw e;
}

// Null when all required secrets are set and TOKEN_KEY can be used. Otherwise a redirect to the home page, which shows setup (GET while setup is open), or else a 503 page listing the names, never the values.
function notReady(env: Env, request: Request): Response | null {
  const missing = missingSecrets(env);
  if (!missing.length) return tokenKeyOk(env.TOKEN_KEY) ? null : page("Setup needed", "<p>The secret TOKEN_KEY is not valid. Set it to base64 of exactly 32 bytes.</p>", 503);
  if (request.method === "GET" && setupState(env) === "open") return redirect("/");
  return page("Setup needed", `<p>These secrets are not set: ${escapeHtml(missing.join(", "))}.</p>`, 503);
}

/** GET shows the consent page. POST approves or denies; approval sends the owner to Google to prove who they are, and the grant completes in handleLoginCallback. */
export async function handleAuthorize(request: Request, env: Env): Promise<Response> {
  const blocked = notReady(env, request);
  if (blocked) return blocked;
  const oauth = env.OAUTH_PROVIDER;
  try {
    if (request.method === "GET") {
      const authRequest = await oauth.parseAuthRequest(request);
      const details = await oauth.describeConsent(authRequest);
      const consent = await oauth.beginConsent(authRequest);
      const res = page("Allow access", consentPage(details, consent.handle, env), 200, false);
      for (const [k, v] of consent.headers) res.headers.append(k, v);
      // This page loads no script, so its policy allows none.
      res.headers.set("content-security-policy", "default-src 'none'; style-src 'self'; base-uri 'none'; frame-ancestors 'none'");
      return res;
    }
    if (request.method !== "POST") return new Response("Method not allowed", { status: 405 });
    const form = await request.formData().catch(() => null);
    if (!form) return page("Cannot continue", "<p>The form could not be read.</p>", 400);
    const handle = String(form.get("handle") ?? "");
    if (form.get("decision") !== "approve") {
      const denied = await oauth.denyConsent(request, handle);
      return redirect(denied.redirectTo, denied.headers);
    }
    const approved = await oauth.approveConsent(request, handle);
    const { state, headers } = await oauth.beginUpstream(approved.request, { data: {}, headers: approved.headers });
    return redirect(
      authUrl(env, {
        redirect_uri: `${publicOrigin(env, request)}/login/callback`,
        scope: "openid email",
        state,
        prompt: "select_account",
      }),
      headers,
    );
  } catch (e) {
    if (e instanceof AuthorizationError && e.redirectTo) return redirect(e.redirectTo);
    return errorPage(e);
  }
}

/** Starts the accounts-page sign-in. A random nonce goes in the Google `state` and in a signed ten minute cookie; the callback requires both to match. */
export async function handleUiLogin(request: Request, env: Env): Promise<Response> {
  const blocked = notReady(env, request);
  if (blocked) return blocked;
  const nonce = randomToken();
  const cookie = await sealCookie(env, "ui-login", { nonce, exp: Date.now() + 10 * 60_000 });
  const headers = new Headers({ "set-cookie": setCookie(UI_LOGIN_COOKIE, cookie, 600) });
  return redirect(
    authUrl(env, {
      redirect_uri: `${publicOrigin(env, request)}/login/callback`,
      scope: "openid email",
      state: UI_STATE_PREFIX + nonce,
      prompt: "select_account",
    }),
    headers,
  );
}

// Exchanges the Google code and returns the identity only if its address is an owner. It also marks the server claimed in the Hub.
async function ownerIdentity(request: Request, env: Env, code: string) {
  const tokens = await exchangeCode(env, code, `${publicOrigin(env, request)}/login/callback`);
  const identity = identityFromIdToken(env, tokens.id_token);
  if (!ownerEmails(env).includes(identity.email)) return null;
  await hubStub(env).markClaimed();
  return identity;
}

const forbidden = () => page("Not allowed", "<p>This Google account is not an owner of this server.</p>", 403);

/** Google redirects here for both flows. A `state` starting with ui~ is the page sign-in; any other is resumed through the OAuth provider (finishUpstream). */
export async function handleLoginCallback(request: Request, env: Env): Promise<Response> {
  const blocked = notReady(env, request);
  if (blocked) return blocked;
  const url = new URL(request.url);
  const state = url.searchParams.get("state") ?? "";
  const code = url.searchParams.get("code");
  try {
    if (state.startsWith(UI_STATE_PREFIX)) {
      const saved = await openCookie<{ nonce: string; exp: number }>(env, "ui-login", cookies(request)[UI_LOGIN_COOKIE]);
      const headers = new Headers({ "set-cookie": clearCookie(UI_LOGIN_COOKIE) });
      // Login CSRF check: the nonce Google returns must match the one in this browser's cookie.
      if (!saved || saved.nonce !== state.slice(UI_STATE_PREFIX.length)) return page("Sign-in expired", '<p>Start again from <a href="/">the home page</a>.</p>', 400);
      if (!code) return page("Sign-in cancelled", '<p><a href="/">Back</a></p>', 400);
      const identity = await ownerIdentity(request, env, code);
      if (!identity) return forbidden();
      headers.append("set-cookie", await startSession(env, identity.email));
      return redirect("/", headers);
    }

    const resumed = await env.OAUTH_PROVIDER.finishUpstream(request);
    if (url.searchParams.get("error") || !code) {
      return redirect(authorizationErrorRedirect(resumed.request, "access_denied"), resumed.headers);
    }
    const identity = await ownerIdentity(request, env, code);
    if (!identity) return forbidden();
    const { redirectTo } = await env.OAUTH_PROVIDER.completeAuthorization({
      request: resumed.request,
      userId: identity.email,
      metadata: {},
      scope: [MCP_SCOPE],
      // mcp.ts reads props.email on every call to check the owner again.
      props: { email: identity.email },
    });
    return redirect(redirectTo, resumed.headers);
  } catch (e) {
    if (e instanceof GoogleAuthError) return page("Sign-in failed", `<p>${escapeHtml(e.message)}</p>`, e.code === "unverified_email" ? 403 : 400);
    return errorPage(e);
  }
}

/** Clears the session cookie and returns to the home page. index.ts checks the request origin before calling it. */
export function logout(): Response {
  const res = withSecurityHeaders(redirect("/", new Headers({ "set-cookie": clearCookie("__Host-session") })));
  return res;
}
