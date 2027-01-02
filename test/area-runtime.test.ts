import { abortAllDurableObjects, reset } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { expect, it } from "vitest";
import { z } from "zod";
import { handleApi } from "../src/api";
import type { Env } from "../src/env";
import { AREAS, deriveAreas, type Area } from "../src/areas";
import { SERVICES } from "../src/providers";
import { startSession } from "../src/session";
import { AREA_BY_TOOL_NAME, BASE_SCOPES, GROUPS, TOOLS, TOOL_BY_NAME } from "../src/tools";
import { OWNER } from "./fake-google";
import { seed, stub } from "./helpers";

it("uses area availability for discovery and dispatch even when the provider has a handler and grant", async () => {
  await reset();
  await abortAllDurableObjects();
  const extra: Area = {
    id: "example", label: "Example", description: "Example area",
    scopes: { google: ["example.read", "example.write"], microsoft: [], zoho: [] },
    groups: [{ id: "example_read", label: "Read examples", description: "Read examples", defaultOn: true }],
    tools: [{
      name: "example_list", title: "List examples", group: "example_read", description: "List examples",
      scope: "example.read", msScope: "example.read", input: z.object({ account: z.string() }),
      handler: async () => ["allowed"], outlook: async () => ["unexpected"],
    }],
  };
  const catalog = deriveAreas([extra]);
  const tool = extra.tools[0];
  AREAS.push(extra);
  TOOLS.push(tool);
  TOOL_BY_NAME.set(tool.name, tool);
  AREA_BY_TOOL_NAME.set(tool.name, catalog.areaByToolName.get(tool.name)!);
  Object.assign(GROUPS, catalog.groups);
  Object.assign(SERVICES, catalog.services);
  try {
    const hub = stub();
    const call = (account: string) => hub.callTool(tool.name, { account }, "https://example.test");
    await hub.upsertAccount({ sub: "ms:example", provider: "microsoft", email: "other@example.test", scopes: ["example.read"], refreshToken: "fake" });
    expect(await hub.listEnabledTools()).not.toContain(tool.name);
    expect(await call("other")).toMatchObject({ ok: false, text: expect.stringContaining("not available for Microsoft") });
    await seed("missing@example.test", { scopes: BASE_SCOPES });
    expect((await call("missing")).text).toContain("needs_scopes");
    const reader = await seed("reader@example.test", { scopes: [...BASE_SCOPES, "example.read"] });
    expect(await hub.listEnabledTools()).toContain(tool.name);
    expect(await call("reader")).toEqual({ ok: true, text: '["allowed"]' });
    await hub.setSwitch(reader.sub, { group: "example_read" }, false);
    expect((await call("reader")).text).toContain("switched off");
    expect(await hub.listEnabledTools()).not.toContain(tool.name);
    await seed("editor@example.test", { scopes: [...BASE_SCOPES, ...extra.scopes.google] });
    const cookie = (await startSession(env as Env, OWNER)).split(";")[0];
    const response = await handleApi(new Request("https://example.test/api/state", { headers: { cookie } }), env as Env);
    expect(response.status).toBe(200);
    const state = await response.json() as { areas: unknown[]; accounts: { alias: string; areas: unknown[] }[] };
    expect(state.areas).toContainEqual(expect.objectContaining({ id: extra.id, providers: ["google"], tools: [tool.name] }));
    for (const [alias, value] of [["other", "unavailable"], ["reader", "needs_permission"], ["editor", "on"]]) {
      expect(state.accounts.find(a => a.alias === alias)?.areas).toContainEqual({ id: extra.id, state: value });
    }
  } finally {
    AREAS.pop();
    TOOLS.pop();
    TOOL_BY_NAME.delete(tool.name);
    AREA_BY_TOOL_NAME.delete(tool.name);
    delete GROUPS.example_read;
    delete SERVICES.example;
    await reset();
    await abortAllDurableObjects();
  }
});
