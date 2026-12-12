// Worker entry point. The OAuth provider wraps everything: it sends /mcp to mcp.ts after checking the token, and every other path to defaultHandler.
// defaultHandler routes sign-in (authorize.ts), account linking (google-link.ts, microsoft-link.ts, zoho-link.ts), /api/* (api.ts) and static files.
// Env is resolved first (setup.ts resolveEnv) so values saved on the setup page reach every handler.
import { OAuthProvider } from "@cloudflare/workers-oauth-provider";
import { handleApi } from "./api";
import { handleAuthorize, handleLoginCallback, handleUiLogin, logout } from "./authorize";
import type { Env } from "./env";
import { publicOrigin } from "./env";
import { handleGoogleCallback, handleGoogleStart } from "./google-link";
import { handleMicrosoftCallback, handleMicrosoftStart } from "./microsoft-link";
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

/** Worker entry. Resolves env, upgrades plain http to https where the public origin is not loopback, then hands over to the OAuth provider. */
export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContext) {
    const live = await resolveEnv(env);
    const origin = publicOrigin(live, request);
    // The OAuth provider refuses a plain http origin anywhere but loopback, and cookies need https.
    const here = new URL(origin);
    const to = new URL(request.url);
    if (here.protocol === "http:" && !LOOPBACK.has(here.hostname) && to.protocol === "http:") {
      to.protocol = "https:";
      return new Response(null, { status: 308, headers: { location: to.href } });
    }
    return providerFor(origin).fetch(request, live, ctx);
  },
};
