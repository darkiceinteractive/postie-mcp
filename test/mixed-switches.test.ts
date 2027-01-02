import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, expect, it } from "vitest";
import { fake, gmailMessage, installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake, zohoMessage } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { ZOHO_BASE_SCOPES } from "../src/zoho";

const base = "https://example.test";
const call = async (name: string, args: Record<string, unknown>) => {
  const r = await stub().callTool(name, args, base);
  return { ...r, json: r.ok ? JSON.parse(r.text) : null };
};

async function accounts() {
  const g = await seed("g@example.test");
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  const m = await stub().upsertAccount({ sub: "ms:id-m", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: MS_BASE_SCOPES, provider: "microsoft" });
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  zohoFake.codes["z-code"] = { zuid: 8800001, email: "z@example.test", scope: ZOHO_BASE_SCOPES.join(" ") };
  const linked = await stub().linkZoho("z-code", `${base}/zoho/callback`, ZOHO_BASE_SCOPES, "au");
  if ("error" in linked) throw new Error(linked.error);
  return { g, m, z: linked.account };
}

beforeAll(installFake);
beforeEach(async () => {
  fake.reset(); msFake.reset(); zohoFake.reset();
  await reset(); await abortAllDurableObjects();
});

it("fan-out isolates three providers and respects read switch changes", async () => {
  const a = await accounts();
  fake.mailboxes["g@example.test"] = [[gmailMessage({ id: "gm1", threadId: "gt1", from: "sender@example.test", to: "g@example.test", subject: "Quarterly", body: "g", messageId: "<gm1@example.test>" })]];
  msFake.mailboxes["m@example.test"] = [msMessage({ id: "mm1", conv: "mt1", from: "sender@example.test", to: "m@example.test", subject: "Quarterly", body: "m" })];
  zohoFake.mailbox("z@example.test").messages = [zohoMessage({ id: "201", thread: "7001", from: "sender@example.test", to: "z@example.test", subject: "Quarterly", body: "z" })];
  const search = () => call("search", { account: "all", query: "quarterly" });
  const first = await search();
  expect(first.ok, first.text).toBe(true);
  expect(first.json.errors).toEqual([]);
  expect(Object.fromEntries(first.json.results.map((x: any) => [x.account, x.threads.map((t: any) => t.thread_id)]))).toEqual({ g: ["gt1"], m: ["mt1"], z: ["7001"] });
  await stub().setSwitch(a.m.sub, { group: "read" }, false);
  const denied = await search();
  expect(denied.ok, denied.text).toBe(true);
  expect(denied.json.results.map((x: any) => x.account).sort()).toEqual(["g", "z"]);
  expect(denied.json.errors).toHaveLength(1);
  expect(denied.json.errors[0]).toMatchObject({ account: "m", error: expect.stringMatching(/switched off/) });
  await stub().setSwitch(a.m.sub, { group: "read" }, true);
  expect((await search()).json.results.map((x: any) => x.account).sort()).toEqual(["g", "m", "z"]);
  await stub().setSwitch(a.m.sub, { group: "read" }, false);
  const again = await search();
  expect(again.json.results.map((x: any) => x.account).sort()).toEqual(["g", "z"]);
  expect(again.json.errors[0]).toMatchObject({ account: "m", error: expect.stringMatching(/switched off/) });
});

it("isolates each account's Send switch through denial, enable, fake send and re-disable", async () => {
  const a = await accounts();
  const ids: Record<string, string> = {};
  for (const alias of ["g", "m", "z"]) {
    const draft = await call("create_draft", { account: alias, to: ["recipient@example.test"], subject: `Draft ${alias}`, body: "synthetic only" });
    expect(draft.ok, draft.text).toBe(true);
    ids[alias] = draft.json.draft_id;
  }
  const sends = () => [fake.calls.filter(c => c.path === "drafts/send").length, msFake.calls.filter(c => c.kind === "graph" && c.path.endsWith("/send")).length, zohoFake.sent.length];
  const attempt = (alias: string) => call("send_draft", { account: alias, draft_id: ids[alias] });
  for (const alias of ["g", "m", "z"] as const) {
    expect((await attempt(alias)).text).toMatch(/switched off/);
    expect(sends()).toEqual([0, 0, 0]);
  }
  for (const [i, alias] of (["g", "m", "z"] as const).entries()) {
    await stub().setSwitch(a[alias].sub, { group: "send" }, true);
    for (const other of (["g", "m", "z"] as const).slice(i + 1)) expect((await attempt(other)).text).toMatch(/switched off/);
    const sent = await attempt(alias);
    expect(sent.ok, sent.text).toBe(true);
    expect(sent.json).toMatchObject({ account: alias, sent: true });
    expect(sends()).toEqual([Number(i >= 0), Number(i >= 1), Number(i >= 2)]);
    await stub().setSwitch(a[alias].sub, { group: "send" }, false);
    const after = await attempt(alias);
    expect(after.ok).toBe(false);
    expect(after.text).toMatch(/switched off/);
    expect(sends()).toEqual([Number(i >= 0), Number(i >= 1), Number(i >= 2)]);
  }
  const current = await stub().listAccounts();
  expect(current.map(x => [x.sub, x.status]).sort()).toEqual([a.g, a.m, a.z].map(x => [x.sub, x.status]).sort());
});
