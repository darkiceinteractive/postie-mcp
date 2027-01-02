// JSON API for the accounts page, under /api/. index.ts routes here; this file calls the Hub.
// Only /api/setup works before sign-in. Everything else needs an owner session, and any change needs a same-origin request.
// Access rules are not decided here: switches are stored through the Hub, which enforces them (gate() in hub.ts).
import { version } from "../package.json";
import { errorClass } from "./call-log";
import { hubStub, missingSecrets, ownerEmails, publicOrigin, type Env } from "./env";
import type { Group, ToolDef } from "./tools";
import { AREA_BY_TOOL_NAME, GROUPS, TOOLS, connectorTools, describeOnce } from "./tools";
import { originAllowed, readSession, withSecurityHeaders } from "./session";
import { MS_SIGN_IN_SCOPES } from "./microsoft";
import { MS_LINK_SCOPES } from "./microsoft-link";
import { PROVIDERS, SERVICES, SERVICE_IDS, serviceScopes } from "./providers";
import { hasArea, hasService, installedAreas, installedTool } from "./features";
import { AREAS, areaState } from "./areas";
import { ZOHO_LINK_SCOPES } from "./zoho-link";
import { readCapped } from "./events";
import { SETUP_SCOPES, forgetWorkerConfig, registrableDomain, setupCodeUsable, setupState } from "./setup";

function setupScopes(env: Env, provider: "google" | "microsoft" | "zoho") {
  const base = { google: SETUP_SCOPES, microsoft: MS_LINK_SCOPES, zoho: ZOHO_LINK_SCOPES }[provider];
  const identity = { google: ["openid", "email", "profile"], microsoft: [...MS_SIGN_IN_SCOPES, "User.Read"],
    zoho: ["ZohoMail.accounts.READ", "ZohoMail.folders.READ"] };
  return {
    required: hasArea(env, "mail") ? base.required : identity[provider],
    optional: serviceScopes(provider, SERVICE_IDS.filter(id => hasService(env, id))),
  };
}

/** Largest setup POST body read, in bytes. The page sends far less. */
const SETUP_BODY_MAX = 8192;
const toolBytes = new WeakMap<ToolDef, number>();

function connectorSize(tools: ToolDef[]): number | null {
  try {
    let bytes = new TextEncoder().encode('{"tools":[]}').length + Math.max(0, tools.length - 1);
    for (const tool of tools) {
      let size = toolBytes.get(tool);
      if (size === undefined) {
        size = new TextEncoder().encode(JSON.stringify(describeOnce(tool))).length;
        toolBytes.set(tool, size);
      }
      bytes += size;
    }
    return Math.ceil(bytes / 4);
  } catch {
    return null;
  }
}

const json = (data: unknown, status = 200) =>
  withSecurityHeaders(Response.json(data, { status, headers: { "cache-control": "no-store" } }));

/** Routes /api/* in order: open setup routes first, then the owner session check, then owner-only routes. */
export async function handleApi(request: Request, env: Env): Promise<Response> {
  const url = new URL(request.url);
  const path = url.pathname;

  if (path === "/api/setup" && request.method === "GET") {
    const origin = publicOrigin(env, request);
    const setup = setupState(env);
    return json({
      missing: missingSecrets(env),
      redirectUris: [`${origin}/login/callback`, `${origin}/google/callback`],
      mcpUrl: `${origin}/mcp`,
      setup,
      ...(setup === "off" && env.SETUP_CODE ? { setupCodeTooShort: true } : {}),
      origin,
      homeUrl: origin,
      privacyUrl: `${origin}/privacy`,
      authorizedDomain: registrableDomain(origin),
      scopes: setupScopes(env, "google"),
    });
  }

  // signedIn needs a valid session cookie and an address that is still an owner, as the owner list can change after a cookie is issued.
  const session = await readSession(env, request);
  const signedIn = !!session && ownerEmails(env).includes(session.email);

  if (path === "/api/setup" && request.method === "POST") {
    if (!originAllowed(env, request)) return json({ error: "bad_origin" }, 403);
    // No session is needed here: the setup code is the credential, checked in hub.saveSetup, which also wants a session once an owner has signed in.
    if (!setupCodeUsable(env)) return json({ error: "setup_unavailable" }, 404);
    if (Number(request.headers.get("content-length") ?? 0) > SETUP_BODY_MAX) return json({ error: "bad_request" }, 400);
    const { text: raw, over } = await readCapped(request.body, SETUP_BODY_MAX);
    if (over) return json({ error: "bad_request" }, 400);
    let body: Record<string, unknown> = {};
    try {
      body = (JSON.parse(raw) ?? {}) as Record<string, unknown>;
    } catch {}
    const str = (v: unknown) => (typeof v === "string" ? v : "");
    const result = await hubStub(env).saveSetup(
      { code: str(body.code), ownerEmail: str(body.ownerEmail), clientId: str(body.clientId), clientSecret: str(body.clientSecret) },
      signedIn,
      (request.headers.get("cf-connecting-ip") ?? "").slice(0, 64),
      session?.email,
    );
    // Drop this isolate's cached config so the new values apply at once.
    if ("ok" in result) forgetWorkerConfig();
    return "ok" in result ? json({ ok: true }) : json({ error: result.error }, result.status);
  }

  // Everything below is owner-only.
  if (!session || !signedIn) return json({ error: "sign_in_required" }, 401);
  if (!originAllowed(env, request)) return json({ error: "bad_origin" }, 403);
  const hub = hubStub(env);

  if (path === "/api/state" && request.method === "GET") {
    const origin = publicOrigin(env, request);
    const [{ accounts, enabled }, microsoft, zoho, webhooks] = await Promise.all([hub.accountState(), hub.microsoftState(), hub.zohoState(), hub.listEventSubscriptions()]);
    const enabledTools = new Set(enabled);
    const installed = installedAreas(env);
    return json({
      owner: session.email,
      version,
      ...(env.DEMO_MODE === "1" ? { demo: true } : {}),
      microsoft: { ...microsoft, redirectUri: `${origin}/microsoft/callback`, scopes: setupScopes(env, "microsoft") },
      zoho: { ...zoho, redirectUri: `${origin}/zoho/callback`, scopes: setupScopes(env, "zoho") },
      accounts: accounts.map((account) => ({
        ...account,
        areas: installed.map((area) => ({ id: area.id, state: area.eligible && !area.eligible(account) ? "unavailable" : areaState(area, account.provider, account.scopes, PROVIDERS[account.provider].hasScope) })),
      })),
      // The host only: the path and query of a webhook address often hold a key.
      webhooks: webhooks.map(({ id, name, arguments: args, accountEmail, url: address, createdAt, refreshBefore, active, lastDeliveryAt, lastError }) => (
        { id, name, arguments: args, accountEmail, host: new URL(address).host, createdAt, refreshBefore, active, lastDeliveryAt, lastError })),
      areas: installed.map((area) => {
        const supported = connectorTools(area.id);
        return {
          id: area.id, label: area.label, description: area.description, groups: area.groups,
          tools: area.tools.map((tool) => tool.name),
          toolCount: supported.length,
          estimatedTokens: connectorSize(supported),
          enabled: area.tools.some((tool) => tool.name !== "list_accounts" && enabledTools.has(tool.name)),
          mcpUrl: `${origin}/mcp/${encodeURIComponent(area.id)}`,
          providers: (Object.keys(area.scopes) as (keyof typeof area.scopes)[]).filter((provider) => area.scopes[provider].length > 0),
          included: !!area.included,
        };
      }),
      groups: Object.entries(GROUPS).filter(([id]) => (id === "read" && installed.length > 0) || installed.some(a => a.groups.some(g => g.id === id))).map(([id, g]) => ({ id, ...g })),
      services: Object.entries(SERVICES).filter(([id]) => hasService(env, id)).map(([id, s]) => ({ id, label: s.label, description: s.description, areaId: AREAS.find((area) => area.id === id || id in (area.services ?? {}))?.id, providers: (Object.keys(s.scopes) as (keyof typeof s.scopes)[]).filter((provider) => s.scopes[provider].length > 0) })),
      tools: TOOLS.filter(t => installedTool(env, t)).map((t) => ({
        name: t.name, group: t.group, scope: t.scope, description: t.description,
        providers: (Object.keys(PROVIDERS) as (keyof typeof PROVIDERS)[]).filter((provider) =>
          t.noAccount || (!!AREA_BY_TOOL_NAME.get(t.name)?.scopes[provider]?.length && !!PROVIDERS[provider].handlerFor(t))),
      })),
      mcpUrl: `${origin}/mcp`,
    });
  }

  let body: Record<string, unknown> = {};
  if (request.method === "POST") {
    const { text, over } = await readCapped(request.body, 65_536);
    if (over) return json({ error: "request_too_large" }, 413);
    if (text) {
      try {
        const parsed: unknown = JSON.parse(text);
        if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return json({ error: "bad_request" }, 400);
        body = parsed as Record<string, unknown>;
      } catch {
        return json({ error: "bad_request" }, 400);
      }
    }
  }

  if (path === "/api/microsoft" && request.method === "POST") {
    const result = await hub.saveMicrosoftClient(typeof body.clientId === "string" ? body.clientId : "", typeof body.clientSecret === "string" ? body.clientSecret : "", typeof body.secretExpires === "string" ? body.secretExpires : body.secretExpires == null ? "" : "not a date");
    return "ok" in result ? json({ ok: true }) : json({ error: result.error }, 400);
  }

  if (path === "/api/zoho" && request.method === "POST") {
    const result = await hub.saveZohoClient(typeof body.clientId === "string" ? body.clientId : "", typeof body.clientSecret === "string" ? body.clientSecret : "");
    return "ok" in result ? json({ ok: true }) : json({ error: result.error }, 400);
  }

  const webhook = /^\/api\/webhooks\/(sub_[0-9a-f]{24})$/.exec(path);
  if (webhook && request.method === "DELETE") {
    return (await hub.removeEventSubscription(webhook[1])) ? json({ ok: true }) : json({ error: "not_found" }, 404);
  }

  const m = /^\/api\/accounts\/([^/]+)(?:\/(alias|default|switch|check|photo))?$/.exec(path);
  if (!m) return json({ error: "not_found" }, 404);
  let sub: string;
  try {
    sub = decodeURIComponent(m[1]);
  } catch {
    return json({ error: "bad_request" }, 400);
  }
  const action = m[2];

  if (request.method === "GET" && action === "photo") {
    const photo = await hub.accountPhoto(sub);
    if (!photo) return withSecurityHeaders(new Response(null, { status: 204, headers: { "cache-control": "private, max-age=3600" } }));
    return withSecurityHeaders(new Response(photo.bytes, { headers: { "content-type": photo.type, "cache-control": "private, max-age=86400" } }));
  }

  try {
    if (request.method === "DELETE" && !action) {
      const result = await hub.removeAccount(sub);
      return json(result, "error" in result ? 400 : 200);
    }
    if (request.method === "POST" && action === "alias") {
      const result = await hub.setAlias(sub, String(body.alias ?? ""));
      return "error" in result ? json({ error: result.error }, 400) : json(result.account);
    }
    if (request.method === "POST" && action === "default") {
      const result = await hub.setDefault(sub);
      return json(result, "error" in result ? 400 : 200);
    }
    if (request.method === "POST" && action === "check") {
      const result = await hub.checkAccount(sub);
      return result ? json(result) : json({ error: "not_found" }, 404);
    }
    if (request.method === "POST" && action === "switch") {
      if (typeof body.on !== "boolean" || (typeof body.group === "string") === (typeof body.tool === "string")) return json({ error: "bad_request" }, 400);
      const result = await hub.setSwitch(sub, typeof body.group === "string" ? { group: body.group as Group } : { tool: body.tool as string }, body.on);
      return json(result, "error" in result ? 400 : 200);
    }
  } catch (e) {
    // A refusal is returned by the Hub, so anything thrown is a fault.
    console.error("account change failed", errorClass(e));
    return json({ error: e instanceof Error ? e.message : "failed" }, 400);
  }
  return json({ error: "not_found" }, 404);
}
