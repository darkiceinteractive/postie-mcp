import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { AREAS } from "../src/areas";
import { PROVIDERS, SERVICES } from "../src/providers";
import { describeOnce, type ToolDef } from "../src/tools";
import { fake, installFake } from "./fake-google";
import { msFake } from "./fake-microsoft";
import { zohoFake } from "./fake-zoho";
import { stub } from "./helpers";

const samples: Record<string, unknown> = {
  to: ["recipient@example.test"], with: ["reader@example.test"], subject: "Sample",
  body: "Text", text: "Note", query: "sample", format: "pdf", values: [["test"]],
  start: "2026-12-15T09:00:00Z", end: "2026-12-15T10:00:00Z", response: "accept",
  duration_minutes: 15, expected_count: 1, space_id: "chat:example", range: "A1:A1",
};

function fixture(def: ToolDef) {
  const schema = describeOnce(def).inputSchema;
  const input: Record<string, unknown> = { account: "restricted" };
  if (def.name === "update_event" || def.name === "update_task") input.title = "New title";
  if (def.name === "create_contact" || def.name === "update_contact") input.name = "New name";
  for (const key of (schema.required as string[] | undefined) ?? []) {
    if (key !== "account") input[key] = samples[key] ?? "sample";
  }
  expect(def.input.safeParse(input).success, def.name + " must reach the permission check").toBe(true);
  return input;
}

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
});

for (const provider of ["google", "microsoft", "zoho"] as const) {
  const p = PROVIDERS[provider];
  const scopes = [...new Set([...p.baseScopes, ...Object.values(SERVICES).flatMap(s => s.scopes[provider])])];
  const account = (alias: string, grants: string[]) => stub().upsertAccount({
    sub: provider + ":us:" + alias, email: alias + "@example.test", chatEligible: true,
    provider, scopes: grants, refreshToken: crypto.randomUUID(),
  });
  describe(provider + " permissions with a second unrestricted account", () => {
    for (const area of AREAS) {
      it(area.id + " refuses each disabled group, disabled tool and absent grant before provider access", async () => {
        const primary = await account("primary", scopes);
        const restricted = await account("restricted", scopes);
        const defs = area.tools.filter(t => !t.noAccount && p.handlerFor(t));
        expect(defs.length).toBeGreaterThan(0);
        const hub = stub();
        for (const { id: group } of area.groups) {
          await hub.setSwitch(primary.sub, { group }, true);
          await hub.setSwitch(restricted.sub, { group }, false);
        }
        const enabled = await hub.listEnabledTools();
        async function refused(def: ToolDef, reason: RegExp) {
          const result = await hub.callTool(def.name, fixture(def), "https://example.test");
          expect(result.ok, def.name).toBe(false);
          expect(result.text, def.name).toMatch(reason);
        }
        for (const def of defs) {
          expect(enabled).toContain(def.name);
          await hub.setSwitch(restricted.sub, { tool: def.name }, true);
          await refused(def, /switched off|switch is off/);
          await hub.setSwitch(restricted.sub, { tool: def.name }, false);
        }
        for (const { id: group } of area.groups) await hub.setSwitch(restricted.sub, { group }, true);
        for (const def of defs) {
          await refused(def, /switched off|unticked/);
          await hub.setSwitch(restricted.sub, { tool: def.name }, true);
        }
        await account("restricted", []);
        for (const def of defs) await refused(def, /needs_scopes|not granted/);
        for (const def of defs) {
          const parsed = def.input.parse(fixture(def));
          const needs = [p.scopeFor(def), ...(def.requiredScopes?.(provider, parsed) ?? [])];
          for (const need of new Set(needs)) {
            if (!need) continue;
            const remaining = scopes.filter(scope => !p.hasScope([scope], need));
            expect(remaining.length, def.name + " must have a positive grant control").toBeLessThan(scopes.length);
            await account("restricted", remaining);
            const result = await hub.callTool(def.name, fixture(def), "https://example.test");
            expect(result.ok, def.name + " without " + need).toBe(false);
            expect(result.text).toContain("needs_scopes");
            expect(result.text).toContain(need);
          }
        }
        for (const def of area.tools.filter(t => !t.noAccount && !p.handlerFor(t))) {
          await refused(def, /not available/);
        }
        expect(fake.calls).toHaveLength(0);
        expect(msFake.calls).toHaveLength(0);
        expect(zohoFake.calls).toHaveLength(0);
      });
    }
  });
}
