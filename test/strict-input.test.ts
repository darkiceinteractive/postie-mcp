// An argument a tool does not know is refused, not dropped: a dropped one reports a success that did not do what was asked.
import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { AREAS } from "../src/areas";
import { TOOLS } from "../src/tools";
import { fake, installFake } from "./fake-google";
import { seed, stub } from "./helpers";
import { bearer, ORIGIN, rpc } from "./mcp-client";

const SCOPES = [...new Set(AREAS.flatMap((a) => [...a.scopes.google, ...Object.values(a.services ?? {}).flatMap((s) => s.scopes.google)]))];

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  await reset();
  await abortAllDurableObjects();
});

async function link() {
  const account = await stub().upsertAccount({ sub: "sub-work", email: "work@example.test", refreshToken: "rt-work@example.test", scopes: SCOPES });
  for (const group of AREAS.flatMap((area) => area.groups)) {
    if (!group.defaultOn) await stub().setSwitch(account.sub, { group: group.id }, true);
  }
}

// Every object in a schema, however deeply it is nested.
function objects(schema: unknown): Record<string, unknown>[] {
  if (!schema || typeof schema !== "object") return [];
  const node = schema as Record<string, unknown>;
  return [...(node.type === "object" ? [node] : []), ...Object.values(node).flatMap(objects)];
}

describe("unknown arguments", () => {
  it("are declared as not allowed by every tool in the list, nested objects included", async () => {
    await seed("work@example.test");
    const listed = (await rpc(await bearer(), "tools/list")).body.result.tools as { name: string; inputSchema: unknown }[];
    expect(listed.length).toBeGreaterThan(TOOLS.length);
    const open = listed.filter((t) => objects(t.inputSchema).some((o) => o.additionalProperties !== false)).map((t) => t.name);
    expect(open).toEqual([]);
  });

  it("are refused by name by every tool before any provider request", async () => {
    await link();
    for (const { name } of TOOLS) {
      const result = await stub().callTool(name, { not_a_setting: 1 }, ORIGIN);
      expect({ name, ok: result.ok, named: result.text.includes('Unrecognized key: "not_a_setting"') }).toEqual({ name, ok: false, named: true });
    }
    expect(fake.calls).toEqual([]);
  });

  it.each([
    ["create_draft", { to: ["x@example.test"], subject: "Invoice", body: "Attached.", attachments: [{ filename: "invoice.pdf" }] }, "attachments"],
    ["send_draft", { draft_id: "d1", dry_run: true }, "dry_run"],
    ["create_event", { title: "Weekly", start: "2026-12-14T09:00:00Z", end: "2026-12-14T10:00:00Z", recurrence: "RRULE:FREQ=WEEKLY" }, "recurrence"],
    ["create_contact", { name: "Sam", phones: [{ number: "0400 000 000", label: "desk" }] }, "label"],
  ])("stop %s over MCP with nothing written", async (name, args, key) => {
    await link();
    const { body } = await rpc(await bearer(), "tools/call", { name, arguments: { account: "work", ...args } });
    expect(body.result.isError).toBe(true);
    expect(body.result.content[0].text).toContain(`Unrecognized key: "${key}"`);
    expect(fake.calls).toEqual([]);
  });
});
