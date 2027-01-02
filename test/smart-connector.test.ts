import { abortAllDurableObjects, reset } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { afterEach, beforeAll, beforeEach, expect, it } from "vitest";
import { version } from "../package.json";
import { AREAS } from "../src/areas";
import { SCOPES } from "../src/tools";
import { fake, gmailMessage, installFake, OWNER, personFixture } from "./fake-google";
import { seed, stub } from "./helpers";
import { bearer, go, rpc, uiLogin } from "./mcp-client";

const path = "/mcp/smart";
const scopes = [...new Set(AREAS.flatMap(area => area.scopes.google))];
const start = "2026-11-20T00:00:00Z";
const end = "2026-11-27T00:00:00Z";

const vars = env as unknown as { POSTIE_AREAS?: string };
const original = vars.POSTIE_AREAS;
afterEach(() => {
  if (original === undefined) delete vars.POSTIE_AREAS;
  else vars.POSTIE_AREAS = original;
});
beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  await reset();
  await abortAllDurableObjects();
});

async function invoke(token: string, name: string, args: Record<string, unknown> = {}) {
  const { res, body } = await rpc(token, "tools/call", { name, arguments: args }, path);
  expect(res.status).toBe(200);
  expect(body.result?.isError, JSON.stringify(body)).toBe(false);
  return JSON.parse(body.result.content[0].text);
}

it("exposes only the three smart tools and refuses an area tool on that route", async () => {
  await seed("ready@example.test", { scopes });
  const token = await bearer(OWNER, path);
  const list = await rpc(token, "tools/list", {}, path);
  expect(list.res.status).toBe(200);
  expect(list.body.result.tools.map((tool: { name: string }) => tool.name).sort())
    .toEqual(["find_person", "list_accounts", "postie_status"]);
  const denied = await rpc(token, "tools/call", { name: "search", arguments: { account: "ready", query: "test" } }, path);
  expect(denied.body.error ?? denied.body.result?.isError).toBeTruthy();
});

it("keeps a sheets-only server narrow across discovery, setup, stale tools and cross-area reads", async () => {
  vars.POSTIE_AREAS = "sheets";
  await seed("ready@example.test", { scopes });
  const token = await bearer(OWNER, path);
  const status = await invoke(token, "postie_status");
  expect(status.version).toBe(version);
  expect(status.server_connected).toBe(true);
  expect(status.areas.find((a: any) => a.area === "mail").state).toBe("not_installed");
  expect(status.areas.find((a: any) => a.area === "sheets").accounts[0].state).toBe("ready");
  const names = (await rpc(token, "tools/list")).body.result.tools.map((t: any) => t.name);
  expect(names).toContain("get_workbook");
  expect(names).not.toContain("search");
  const before = fake.calls.length;
  expect((await stub().callTool("search", { account: "ready", query: "test" }, "https://example.com")).ok).toBe(false);
  const results = await invoke(token, "find_person", { name: "Ada Lovelace", email: "ada@example.test" });
  expect(results.calls).toBe(0);
  expect(results.coverage.find((entry: any) => entry.area === "search").setup)
    .toMatchObject({ area: "mail", state: "not_installed", manage_url: "https://example.com/" });
  expect(fake.calls).toHaveLength(before);
  const { jar } = await uiLogin(OWNER);
  const state = await (await go(jar, "/api/state")).json() as any;
  expect(state.areas.map((a: any) => a.id)).toEqual(["sheets"]);
  expect(state.microsoft.scopes.required).not.toContain("Mail.Send");
  expect((await go(jar, "/google/start?services=calendar")).status).toBe(403);
  const url = new URL((await go(jar, "/google/start?services=sheets")).headers.get("location")!);
  expect(url.searchParams.get("scope")).not.toContain("gmail");
});

it("distinguishes server access from having an account, and fails closed for an invalid selection", async () => {
  vars.POSTIE_AREAS = "mail,unknown";
  const token = await bearer(OWNER, path);
  const status = await invoke(token, "postie_status");
  expect(status.server_connected).toBe(true);
  expect(status.connected).toBe(false);
  expect(status.next).toContain("Link");
  expect(status.areas.every((a: any) => a.state === "not_installed")).toBe(true);
});

it("reports permissions and changed switches without provider calls or hidden accounts", async () => {
  const ready = await seed("ready@example.test", { scopes });
  await seed("limited@example.test", { scopes: [SCOPES.read] });
  const hidden = await seed("hidden@example.test", { scopes });
  await stub().setSwitch(hidden.sub, { tool: "list_accounts" }, false);
  const token = await bearer(OWNER, path);
  const before = fake.calls.length;
  const status = () => invoke(token, "postie_status", { area: "contacts" });
  const initial = await status();
  const accounts = initial.areas[0].accounts;
  expect(accounts).toEqual(expect.arrayContaining([
    expect.objectContaining({ account: "ready", state: "ready" }),
    expect.objectContaining({ account: "limited", state: "permission" }),
  ]));
  expect(JSON.stringify(initial)).not.toContain("hidden");
  expect(JSON.stringify(await invoke(token, "list_accounts"))).not.toContain("hidden");
  await stub().setSwitch(ready.sub, { group: "contacts" }, false);
  const off = await status();
  expect(off.areas[0].accounts.find((account: any) => account.account === "ready")).toMatchObject({ state: "off", tools: { search_contacts: "off" } });
  await stub().setSwitch(ready.sub, { group: "contacts" }, true);
  await stub().setSwitch(ready.sub, { tool: "search_contacts" }, false);
  expect((await status()).areas[0].accounts.find((account: any) => account.account === "ready")).toMatchObject({ state: "off", tools: { search_contacts: "off" } });
  await stub().setSwitch(ready.sub, { tool: "search_contacts" }, true);
  expect((await status()).areas[0].accounts.find((account: any) => account.account === "ready").state).toBe("ready");
  expect(fake.calls).toHaveLength(before);
});

it("uses real handler result shapes for narrow and all-area person searches", async () => {
  const account = "ready@example.test";
  const person = "ada@example.test";
  await seed(account, { scopes });
  fake.contacts[account] = [personFixture({ id: "c1", name: "Ada Lovelace", emails: [person] })];
  fake.mailboxes[account] = [[gmailMessage({ id: "m1", threadId: "t1", from: person, to: account, subject: "Hello", body: "private fixture body", messageId: "<m1@example.test>" })]];
  fake.calendars[account] = [{ id: "primary", summary: "Calendar", primary: true, accessRole: "owner", timeZone: "UTC", events: [{ id: "e1", summary: "Meeting", start: { dateTime: "2026-11-23T09:00:00Z" }, end: { dateTime: "2026-11-23T10:00:00Z" }, attendees: [{ email: person }] }] }];
  fake.drive[account] = [{ id: "f1", name: "Ada Lovelace notes", mimeType: "application/vnd.google-apps.document", parents: ["root"] }];
  const token = await bearer(OWNER, path);
  const before = fake.calls.length;
  const narrow = await invoke(token, "find_person", { name: "Ada Lovelace", email: person, account: "ready", area: "mail", start, end });
  expect(narrow.mail).toEqual([expect.objectContaining({ account: "ready", thread_id: "t1" })]);
  expect(narrow.coverage.map((entry: any) => entry.area)).toEqual(["search"]);
  expect(fake.calls.slice(before).filter(call => ["people", "calendar", "drive"].includes(call.kind))).toEqual([]);
  const all = await invoke(token, "find_person", { name: "Ada Lovelace", account: "ready", start, end });
  expect(all.person.email).toBe(person);
  expect(all.candidates).toEqual([expect.objectContaining({ account: "ready", id: "people/c1", emails: [person] })]);
  expect(all.mail).toEqual([expect.objectContaining({ account: "ready", thread_id: "t1" })]);
  expect(all.appointments).toEqual([expect.objectContaining({ account: "ready", event_id: "e1" })]);
  expect(all.files).toEqual([expect.objectContaining({ account: "ready", file_id: "f1", follow_up: "read_document" })]);
  expect(all.files[0].access).toMatchObject({ area: "docs", state: "ready", connector: "https://example.com/mcp/docs" });
  expect(all.partial).toBe(true);
  expect(JSON.stringify(all)).not.toContain("private fixture body");
});
