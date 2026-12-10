import { hubStub, missingSecrets, ownerEmails, publicOrigin, type Env } from "./env";
import type { Group } from "./tools";
import { GROUPS, TOOLS } from "./tools";
import { originAllowed, readSession, withSecurityHeaders } from "./session";
import { MS_LINK_SCOPES } from "./microsoft-link";
import { SETUP_SCOPES, forgetWorkerConfig, registrableDomain, setupCodeUsable, setupState } from "./setup";

const json = (data: unknown, status = 200) =>
  withSecurityHeaders(Response.json(data, { status, headers: { "cache-control": "no-store" } }));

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
      scopes: SETUP_SCOPES,
    });
  }

  const session = await readSession(env, request);
  const signedIn = !!session && ownerEmails(env).includes(session.email);

  if (path === "/api/setup" && request.method === "POST") {
    if (!originAllowed(env, request)) return json({ error: "bad_origin" }, 403);
    if (!setupCodeUsable(env)) return json({ error: "setup_unavailable" }, 404);
    const raw = await request.text();
    if (raw.length > 8192) return json({ error: "bad_request" }, 400);
    let body: Record<string, unknown> = {};
    try {
      body = (JSON.parse(raw) ?? {}) as Record<string, unknown>;
    } catch {}
    const str = (v: unknown) => (typeof v === "string" ? v : "");
    const result = await hubStub(env).saveSetup(
      { code: str(body.code), ownerEmail: str(body.ownerEmail), clientId: str(body.clientId), clientSecret: str(body.clientSecret) },
      signedIn,
      (request.headers.get("cf-connecting-ip") ?? "").slice(0, 64),
    );
    if ("ok" in result) forgetWorkerConfig();
    return "ok" in result ? json({ ok: true }) : json({ error: result.error }, result.status);
  }

  if (!session || !signedIn) return json({ error: "sign_in_required" }, 401);
  if (!originAllowed(env, request)) return json({ error: "bad_origin" }, 403);
  const hub = hubStub(env);

  if (path === "/api/state" && request.method === "GET") {
    const origin = publicOrigin(env, request);
    return json({
      owner: session.email,
      microsoft: { ...(await hub.microsoftState()), redirectUri: `${origin}/microsoft/callback`, scopes: MS_LINK_SCOPES },
      accounts: await hub.listAccounts(),
      groups: Object.entries(GROUPS).map(([id, g]) => ({ id, ...g })),
      tools: TOOLS.map((t) => ({ name: t.name, group: t.group, scope: t.scope, description: t.description })),
      mcpUrl: `${origin}/mcp`,
    });
  }

  if (path === "/api/microsoft" && request.method === "POST") {
    const body = (await request.json().catch(() => ({}))) as Record<string, unknown>;
    const result = await hub.saveMicrosoftClient(typeof body.clientId === "string" ? body.clientId : "", typeof body.clientSecret === "string" ? body.clientSecret : "");
    return "ok" in result ? json({ ok: true }) : json({ error: result.error }, 400);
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
  const body = request.method === "POST" ? ((await request.json().catch(() => ({}))) as Record<string, unknown>) : {};

  if (request.method === "GET" && action === "photo") {
    const photo = await hub.accountPhoto(sub);
    if (!photo) return withSecurityHeaders(new Response(null, { status: 204, headers: { "cache-control": "private, max-age=3600" } }));
    return withSecurityHeaders(new Response(photo.bytes, { headers: { "content-type": photo.type, "cache-control": "private, max-age=86400" } }));
  }

  try {
    if (request.method === "DELETE" && !action) return json(await hub.removeAccount(sub));
    if (request.method === "POST" && action === "alias") {
      const result = await hub.setAlias(sub, String(body.alias ?? ""));
      return "error" in result ? json({ error: result.error }, 400) : json(result.account);
    }
    if (request.method === "POST" && action === "default") {
      await hub.setDefault(sub);
      return json({ ok: true });
    }
    if (request.method === "POST" && action === "check") {
      const result = await hub.checkAccount(sub);
      return result ? json(result) : json({ error: "not_found" }, 404);
    }
    if (request.method === "POST" && action === "switch") {
      const on = body.on === true;
      if (typeof body.group === "string") return json(await hub.setSwitch(sub, { group: body.group as Group }, on));
      if (typeof body.tool === "string") return json(await hub.setSwitch(sub, { tool: body.tool }, on));
    }
  } catch (e) {
    return json({ error: e instanceof Error ? e.message : "failed" }, 400);
  }
  return json({ error: "not_found" }, 404);
}
