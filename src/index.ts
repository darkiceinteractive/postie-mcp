// Worker entry point. The OAuth provider wraps everything: it sends /mcp to mcp.ts after checking the token, and every other path to defaultHandler.
// defaultHandler routes sign-in (authorize.ts), account linking (google-link.ts, microsoft-link.ts, zoho-link.ts), /api/* (api.ts) and static files.
// Env is resolved first (setup.ts resolveEnv) so values saved on the setup page reach every handler.
import { OAuthProvider } from "@cloudflare/workers-oauth-provider";
import { readCapped } from "./events";
import { handleApi } from "./api";
import { handleAuthorize, handleLoginCallback, handleUiLogin, logout } from "./authorize";
import type { Env } from "./env";
import { hubStub, publicOrigin } from "./env";
import { AREAS } from "./areas";
import { GROUPS } from "./tools";
import type { Group } from "./tools";
import { startSession } from "./session";
import { handleGoogleCallback, handleGoogleStart } from "./google-link";
import { handleMicrosoftCallback, handleMicrosoftStart } from "./microsoft-link";
import { calendarPush } from "./calendar-push";
import { hasArea } from "./features";
import { mcpApiHandler } from "./mcp";
import { handleZohoCallback, handleZohoStart } from "./zoho-link";
import { originAllowed, withSecurityHeaders } from "./session";
import { resolveEnv } from "./setup";

export { Hub } from "./hub";

const ONE_YEAR = 365 * 24 * 3600;

// Everything the OAuth provider does not handle itself.
const defaultHandler: ExportedHandler<Env> = {
  async fetch(request, env) {
    const { pathname } = new URL(request.url);
    if (pathname === "/authorize") return handleAuthorize(request, env);
    if (pathname === "/login" && request.method === "GET") return handleUiLogin(request, env);
    if (pathname === "/login/callback" && request.method === "GET") return handleLoginCallback(request, env);
    if (pathname === "/logout" && request.method === "POST") {
      return originAllowed(env, request) ? logout() : new Response("Forbidden", { status: 403 });
    }
    if (pathname === "/google/start" && request.method === "GET") return handleGoogleStart(request, env);
    if (pathname === "/google/callback" && request.method === "GET") return handleGoogleCallback(request, env);
    if (pathname === "/microsoft/start" && request.method === "GET") return handleMicrosoftStart(request, env);
    if (pathname === "/microsoft/callback" && request.method === "GET") return handleMicrosoftCallback(request, env);
    if (pathname === "/zoho/start" && request.method === "GET") return handleZohoStart(request, env);
    if (pathname === "/zoho/callback" && request.method === "GET") return handleZohoCallback(request, env);
    if (pathname.startsWith("/api/")) return handleApi(request, env);
    // Anything left over is a static file from public/. A missing file gets a plain 404; found files get the security headers.
    if (request.method === "GET" || request.method === "HEAD") {
      const asset = await env.ASSETS.fetch(request);
      return asset.status === 404 ? new Response("Not found", { status: 404 }) : withSecurityHeaders(asset);
    }
    return new Response("Not found", { status: 404 });
  },
};

const providers = new Map<string, OAuthProvider<Env>>();

// One provider per origin, reused, because its metadata URLs are built from the origin.
function providerFor(origin: string): OAuthProvider<Env> {
  let provider = providers.get(origin);
  if (!provider) {
    provider = new OAuthProvider<Env>({
      apiRoute: "/mcp",
      apiHandler: mcpApiHandler as never,
      defaultHandler,
      authorizeEndpoint: "/authorize",
      tokenEndpoint: "/oauth/token",
      clientRegistrationEndpoint: "/oauth/register",
      clientIdMetadataDocumentEnabled: true,
      scopesSupported: ["mcp"],
      refreshTokenTTL: ONE_YEAR,
      refreshTokenIdleTTL: ONE_YEAR,
      resourceMetadata: {
        resource: `${origin}/mcp`,
        authorization_servers: [origin],
        resource_name: "Gmail accounts",
      },
    });
    // Without PUBLIC_URL the origin comes from the Host header, which a caller chooses.
    if (providers.size >= 8) providers.clear();
    providers.set(origin, provider);
  }
  return provider;
}

const LOOPBACK = new Set(["localhost", "127.0.0.1", "[::1]"]);

// The provider issues one audience for /mcp; connector paths are aliases for that same protected resource.
function canonicalResource(value: string, origin: string): string {
  const canonical = `${origin}/mcp`;
  return value === `${canonical}/smart` || value === `${canonical}/all` || AREAS.some((area) => value === `${canonical}/${area.id}`) ? canonical : value;
}

async function connectorResource(request: Request, origin: string): Promise<Request | Response> {
  const url = new URL(request.url);
  if (url.pathname === "/authorize" && request.method === "GET") {
    const values = url.searchParams.getAll("resource");
    if (values.length !== 1) return request;
    const resource = canonicalResource(values[0], origin);
    if (resource === values[0]) return request;
    url.searchParams.set("resource", resource);
    return new Request(url, request);
  }
  if (url.pathname === "/oauth/token" && request.method === "POST" && request.headers.get("content-type")?.split(";")[0].trim().toLowerCase() === "application/x-www-form-urlencoded") {
    const body = await readCapped(request.body, 65_536);
    if (body.over) return new Response("Token request too large", { status: 413 });
    const form = new URLSearchParams(body.text);
    const values = form.getAll("resource");
    if (values.length === 1) form.set("resource", canonicalResource(values[0], origin));
    const headers = new Headers(request.headers);
    headers.delete("content-length");
    return new Request(request, { headers, body: form.toString() });
  }
  return request;
}

/** Worker entry. Resolves env, upgrades plain http to https where the public origin is not loopback, then hands over to the OAuth provider. */
export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContext) {
    const live = await resolveEnv(env);
    if (live.DEMO_MODE === "1") {
      const url = new URL(request.url);
      const origin = request.headers.get("origin");
      const host = request.headers.get("host");
      const allowed = url.origin === "http://127.0.0.1:8791" &&
        (host === null || host === "127.0.0.1:8791") && (origin === null || origin === "http://127.0.0.1:8791") &&
        request.headers.get("sec-fetch-site") !== "cross-site" &&
        (!live.PUBLIC_URL || live.PUBLIC_URL === "http://127.0.0.1:8791") &&
        live.GOOGLE_CLIENT_ID === "test-client.apps.googleusercontent.com" &&
        live.MICROSOFT_CLIENT_ID === "11111111-2222-3333-4444-555555555555" &&
        !live.ZOHO_CLIENT_ID && live.OWNER_EMAILS === "owner@example.test" &&
        [[live.GMAIL_API_BASE, "gmail"], [live.GOOGLE_API_BASE, "gapi"], [live.GOOGLE_OAUTH_BASE, "oauth"],
          [live.MICROSOFT_LOGIN_BASE, "mslogin"], [live.GRAPH_API_BASE, "graph"], [live.GOOGLE_AUTH_URL, "auth"], [live.CHAT_API_BASE, "chat"]]
          .every(([value, path]) => value === `http://127.0.0.1:8792/${path}`);
      if (!allowed) return new Response("Demo requires local fake configuration", { status: 403 });
      const demoConnector = url.pathname === "/mcp" || url.pathname.startsWith("/mcp/");
      if (url.pathname === "/__demo/setup" || demoConnector || url.pathname === "/api/state" || url.pathname.startsWith("/api/accounts/")) {
        const accounts = await hubStub(live).listAccounts();
        if (accounts.some((account) => !["google", "microsoft"].some((provider) => account.provider === provider && account.sub === `demo-${provider}` && account.email === `${provider}@example.test`))) return new Response("Demo requires fake accounts", { status: 403 });
      }
      if (url.pathname === "/__demo/setup" && request.method === "POST") {
        const hub = hubStub(live);
        for (const provider of ["google", "microsoft"] as const) {
          const email = `${provider}@example.test`;
          const sub = `demo-${provider}`;
          const scopes = [...new Set(AREAS.flatMap((area) => [...area.scopes[provider], ...Object.values(area.services ?? {}).flatMap((service) => service.scopes[provider])]))];
          await hub.upsertAccount({ sub, email, provider, scopes, chatEligible: true, refreshToken: `${provider === "google" ? "rt" : "msrt"}-${email}` });
          for (const group of Object.keys(GROUPS)) await hub.setSwitch(sub, { group: group as Group }, true);
        }
        return new Response("Demo ready");
      }
      if (demoConnector) {
        const demoCtx = { waitUntil: ctx.waitUntil.bind(ctx), passThroughOnException: ctx.passThroughOnException.bind(ctx), props: { email: "owner@example.test" } } as unknown as ExecutionContext;
        return mcpApiHandler.fetch!(request as Parameters<NonNullable<typeof mcpApiHandler.fetch>>[0], live, demoCtx);
      }
      if (url.pathname === "/api/setup" && request.method === "GET") return handleApi(request, live);
      if (url.pathname === "/api/state" || url.pathname.startsWith("/api/accounts/")) {
        const headers = new Headers(request.headers);
        headers.set("cookie", (await startSession(live, "owner@example.test")).split(";")[0]);
        return handleApi(new Request(request, { headers }), live);
      }
      if (request.method !== "GET" && request.method !== "HEAD") return new Response("Unavailable in demo", { status: 404 });
      const asset = await live.ASSETS.fetch(request);
      return asset.status === 404 ? new Response("Not found", { status: 404 }) : withSecurityHeaders(asset);
    }
    const origin = publicOrigin(live, request);
    // The OAuth provider refuses a plain http origin anywhere but loopback, and cookies need https.
    const here = new URL(origin);
    const to = new URL(request.url);
    if (here.protocol === "http:" && !LOOPBACK.has(here.hostname) && to.protocol === "http:") {
      to.protocol = "https:";
      return new Response(null, { status: 308, headers: { location: to.href } });
    }
    if (to.pathname.startsWith("/hooks/calendar/")) {
      const provider = to.pathname.slice("/hooks/calendar/".length);
      if (!hasArea(live, "calendar") || live.CALENDAR_PUSH !== "1" || !live.PUBLIC_URL ||
          here.protocol !== "https:" || to.origin !== here.origin || !["google", "microsoft"].includes(provider) ||
          (provider !== "microsoft" && to.search)) return new Response(null, { status: 404 });
      return calendarPush(request, hint => hint.provider === provider ? hubStub(live).calendarHint(hint) : Promise.resolve(false));
    }
    const normalized = await connectorResource(request, origin);
    return normalized instanceof Response ? normalized : providerFor(origin).fetch(normalized, live, ctx);
  },
};
