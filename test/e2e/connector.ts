import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, expect, it } from "vitest";
import { AREAS } from "../../src/areas";
import { version } from "../../package.json";
import { fake, installFake, OWNER } from "../fake-google";
import { msFake, MS_CLIENT_ID, MS_CLIENT_SECRET } from "../fake-microsoft";
import { zohoFake, ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET } from "../fake-zoho";
import { stub } from "../helpers";
import { PROVIDERS } from "../../src/providers";
import type { Provider } from "../../src/mail-tools";
import { authorize, go, ORIGIN, rpc, send, uiLogin } from "../mcp-client";

declare const POSTIE_TRACE_STEPS: boolean;

type Journey = {
  account: string;
  email: string;
  sub: string;
  call: (name: string, args?: Record<string, unknown>) => Promise<any>;
  deny: (name: string, args?: Record<string, unknown>) => Promise<string>;
};

export async function fresh() {
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
}

export async function link(id: string, provider: Provider) {
  const area = AREAS.find(a => a.id === id)!;
  const account = provider;
  const email = account + "@example.test";
  if (provider === "microsoft") await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  if (provider === "zoho") await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  const { jar } = await uiLogin(OWNER);
  const services = [id, ...Object.keys(area.services ?? {})].join(",");
  const start = await go(jar, "/" + provider + "/start?services=" + encodeURIComponent(services));
  expect(start.status).toBe(302);
  const query = new URL(start.headers.get("location")!).searchParams;
  const scope = query.get("scope")!;
  expect(scope.split(/[ ,]+/)).toEqual(expect.arrayContaining(area.scopes[provider]));
  const code = "link-" + provider;
  const params = new URLSearchParams({ code, state: query.get("state")! });
  switch (provider) {
    case "google":
      fake.codes[code] = { sub: "linked-google", email, scope, hd: "example.test", refresh: "rt-" + email };
      break;
    case "microsoft":
      msFake.codes[code] = { id: "linked-ms", email, scope, refresh: "msrt-" + email, tid: "11111111-2222-3333-4444-555555555555" };
      break;
    case "zoho":
      params.set("location", "au");
      params.set("accounts-server", "https://accounts.zoho.com.au");
      zohoFake.codes[code] = { zuid: 123, email, scope: scope.replace(/,/g, " ") };
      break;
  }
  const callback = await go(jar, "/" + provider + "/callback?" + params);
  expect(callback.headers.get("location")).toBe("/?linked=" + account);
  const state = await (await go(jar, "/api/state")).json() as { accounts: { sub: string; email: string; status: string }[] };
  const linked = state.accounts.find(a => a.email === email)!;
  expect(linked.status).toBe("ok");
  const sub = linked.sub;
  const change = async (target: { tool: string } | { group: string }, on: boolean) => {
    const answer = await go(jar, "/api/accounts/" + sub + "/switch", {
      method: "POST", headers: { origin: ORIGIN, "content-type": "application/json" },
      body: JSON.stringify({ ...target, on }),
    });
    expect(answer.status).toBe(200);
    await answer.body?.cancel();
  };
  for (const group of area.groups) if (!group.defaultOn) await change({ group: group.id }, true);
  return { sub, account, email, change };
}

export async function connect(path: string) {
  const challenge = await send(path, { method: "POST", headers: { "content-type": "application/json" }, body: "{}" });
  expect(challenge.status).toBe(401);
  await challenge.body?.cancel();
  const grant = await authorize(OWNER, path);
  const init = await rpc(grant.access_token, "initialize", { protocolVersion: "2025-11-25", capabilities: {}, clientInfo: { name: "test", version: "1" } }, path);
  expect(init.body.result.serverInfo.name).toBe("postie");
  expect(init.body.result.serverInfo.version).toBe(version);
  const notify = await send(path, { method: "POST", headers: { authorization: "Bearer " + grant.access_token, accept: "application/json, text/event-stream", "content-type": "application/json" }, body: JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized" }) });
  expect(notify.status).toBe(202);
  await notify.body?.cancel();
  return grant;
}

export async function renew(path: string, grant: { refresh_token: string; client_id: string }) {
  const response = await send("/oauth/token", {
    method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ grant_type: "refresh_token", client_id: grant.client_id, refresh_token: grant.refresh_token, resource: ORIGIN + path }),
  });
  expect(response.status).toBe(200);
  const next = await response.json() as { access_token: string; refresh_token: string };
  expect(next.access_token).toBeTruthy();
  return next.access_token;
}

export function journey(id: string, run: (ctx: Journey) => Promise<void>, setup?: () => void, provider: Provider = "google") {
  const area = AREAS.find(a => a.id === id)!;
  const path = "/mcp/" + id;
  const expected = [...new Set(["list_accounts", ...area.tools.map(t => t.name)])].sort();
  const supported = [...new Set(["list_accounts", ...area.tools.filter(t => t.noAccount || PROVIDERS[provider].handlerFor(t)).map(t => t.name)])].sort();
  beforeAll(() => { setup?.(); installFake(); });
  it(`Given a linked ${provider} account, when I add ${area.label}, then ${supported.length} supported tools work and the connector survives restart and refresh`, async () => {
    await fresh();
    const fixture = await link(id, provider);
    const grant = await connect(path);
    const list = async (token: string) => (await rpc(token, "tools/list", {}, path)).body.result.tools.map((t: { name: string }) => t.name).sort();
    expect(await list(grant.access_token)).toEqual(expected);
    const covered = new Set<string>();
    const reads = new Map<string, Record<string, unknown>>();
    let activeToken = grant.access_token;
    const trace: string[] = [];
    let step = 0;
    async function invoke(name: string, args: Record<string, unknown>, refused: boolean) {
      const label = `${provider}/${area.label} step ${++step} · ${name}`;
      if (POSTIE_TRACE_STEPS) trace.push(label + (refused ? " (refused)" : " (ok)"));
      expect(expected, label).toContain(name);
      const { res, body } = await rpc(activeToken, "tools/call", { name, arguments: args }, path);
      expect(res.status, label).toBe(200);
      expect(body.result, label).toBeDefined();
      const text = body.result.content[0].text;
      expect(body.result.isError, label + (body.result.isError ? " " + text.slice(0, 180) : "")).toBe(refused);
      if (refused) return text;
      const result = JSON.parse(text);
      expect(result, label).toBeTruthy();
      expect(result.error, label).toBeUndefined();
      if (result.account !== undefined) expect(result.account, label).toBe(fixture.account);
      covered.add(name);
      if (area.tools.find(t => t.name === name)?.readOnly) reads.set(name, args);
      return result;
    }
    const call: Journey["call"] = (name, args = {}) => invoke(name, args, false);
    const deny: Journey["deny"] = (name, args = {}) => invoke(name, args, true);
    const initial = await call("list_accounts");
    expect(initial.accounts).toMatchObject([{ alias: fixture.account, email: fixture.email, status: "ok" }]);
    await run({ ...fixture, call, deny });
    expect([...covered].sort(), "Every supported tool needs a successful result").toEqual(supported);
    const probe = ["list_labels", "list_calendars", "list_folder", "list_contact_groups", "list_task_lists", "list_tasks", "get_document", "get_workbook", "get_presentation", "list_chat_spaces"].find(name => reads.has(name));
    if (!probe) throw new Error("Add a repeatable provider read for " + path);
    const probeArgs = reads.get(probe)!;
    const baseline = await call(probe, probeArgs);
    await fixture.change({ tool: probe }, false);
    expect(await deny(probe, probeArgs)).toContain("switched off");
    await fixture.change({ tool: "list_accounts" }, false);
    expect(await deny("list_accounts")).toContain("switched off");
    await abortAllDurableObjects();
    expect(await deny("list_accounts")).toContain("switched off");
    expect(await deny(probe, probeArgs)).toContain("switched off");
    await fixture.change({ tool: probe }, true);
    expect(await call(probe, probeArgs)).toEqual(baseline);
    await fixture.change({ tool: "list_accounts" }, true);
    expect(await call("list_accounts")).toEqual(initial);
    const renewed = await renew(path, grant);
    activeToken = renewed;
    expect(await call(probe, probeArgs)).toEqual(baseline);
    expect(await list(renewed)).toEqual(expected);
    expect(await call("list_accounts")).toEqual(initial);
    if (POSTIE_TRACE_STEPS) console.info(trace.join("\n"));
  }, 30_000);
}
