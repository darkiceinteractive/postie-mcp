import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { decodeCursor, encodeCursor, OVERLAP_MS } from "../src/events";
import type { RpcOut } from "../src/hub";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { fake, gmailMessage, installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { seed, stub } from "./helpers";

const base = "https://example.test";
const call = (name: string, args: Record<string, unknown> = {}) => stub().callTool(name, args, base);
const lookup = async () => {
  const result = await call("list_accounts");
  expect(result.ok).toBe(true);
  return JSON.parse(result.text).accounts;
};

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  await reset();
  await abortAllDurableObjects();
});

describe("account visibility and selection", () => {
  it("applies each account's lookup and Read switches without hiding it from the owner", async () => {
    expect(await lookup()).toEqual([]);
    const first = await seed("first@example.test");
    const second = await seed("second@example.test");
    const both = await lookup();
    expect(both).toHaveLength(2);
    await stub().setSwitch(first.sub, { tool: "list_accounts" }, false);
    expect(await lookup()).toEqual([{ alias: second.alias, email: second.email, provider: "google", status: second.status, isDefault: false }]);
    await stub().setSwitch(second.sub, { group: "read" }, false);
    expect(await call("list_accounts")).toMatchObject({ ok: false, text: expect.stringMatching(/switched off/) });
    expect(await stub().listAccounts()).toHaveLength(2);
    expect((await call("add_account")).ok).toBe(true);
    await stub().setSwitch(first.sub, { tool: "list_accounts" }, true);
    expect(await lookup()).toEqual([both[0]]);
    await stub().setSwitch(second.sub, { group: "read" }, true);
    expect(await lookup()).toEqual(both);
    expect(fake.calls).toHaveLength(0);
  });

  it("builds the account listing once for lookup and never per mailbox during a search", async () => {
    await seed("one@example.test");
    await seed("two@example.test");
    await runInDurableObject(stub(), async (hub) => {
      const lists = vi.spyOn(hub, "listAccounts");
      try {
        expect((await hub.callTool("list_accounts", {}, base)).ok).toBe(true);
        expect(lists).toHaveBeenCalledTimes(1);
        lists.mockClear();
        const result = await hub.callTool("search", { account: "all", query: "" }, base);
        expect(result.ok).toBe(true);
        expect(JSON.parse(result.text).results).toHaveLength(2);
        expect(lists).not.toHaveBeenCalled();
      } finally {
        lists.mockRestore();
      }
    });
  });

  it("rejects a shared address before provider access, even when the default or switches change", async () => {
    const email = "shared@example.test";
    const google = await seed(email);
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    const outlook = await stub().upsertAccount({
      sub: "ms:id-" + email, email, refreshToken: "msrt-" + email, provider: "microsoft", scopes: MS_BASE_SCOPES,
    });
    const account = email.toUpperCase();
    const refused = { ok: false, text: expect.stringMatching(/alias/i) };
    expect(await call("trash", { account, thread_id: "t1" })).toMatchObject(refused);
    await stub().setDefault(outlook.sub);
    await stub().setSwitch(google.sub, { group: "read" }, false);
    expect(await call("search", { account, query: "" })).toMatchObject(refused);
    expect(await call("check_new_mail", { account })).toMatchObject(refused);
    expect(await stub().pollEvents({ name: "email.received", arguments: { account } }))
      .toMatchObject({ error: { message: expect.stringMatching(/alias/i) } });
    expect(fake.calls).toHaveLength(0);
    expect(msFake.calls).toHaveLength(0);

    await stub().setSwitch(google.sub, { group: "read" }, true);
    for (const [selector, expected] of [[google.alias.toUpperCase(), google.alias], [outlook.alias, outlook.alias], ["default", outlook.alias]]) {
      const result = await call("search", { account: selector, query: "" });
      expect(result.ok).toBe(true);
      expect(JSON.parse(result.text).account).toBe(expected);
    }
    expect((await call("check_new_mail", { account: outlook.alias })).ok).toBe(true);
    expect(await stub().pollEvents({ name: "email.received", arguments: { account: google.alias } })).toHaveProperty("result.cursor");
  });
});

it("keeps colliding message IDs in their own mailbox overlap windows without replay", async () => {
  const a = await seed("a@example.test");
  const b = await seed("b@example.test");
  const now = Date.now();
  const start = now - 2 * OVERLAP_MS;
  const cursor = encodeCursor({ v: 1, n: "email.received", a: { [a.sub]: { w: start, s: [] }, [b.sub]: { w: start, s: [] } } });
  for (const [to, time] of [[a.email, now], [b.email, now - OVERLAP_MS - 60_000]] as const) {
    fake.mailboxes[to] = [[gmailMessage({
      id: "shared", threadId: "same", subject: to, body: "test", to, from: "sender@example.test",
      messageId: "<shared@example.test>", date: new Date(time).toUTCString(),
    })]];
  }
  const params = { name: "email.received", arguments: { account: "all" } };
  const first = await stub().pollEvents({ ...params, cursor }) as RpcOut;
  if ("error" in first) throw Error(first.error.message);
  expect(first.result.events).toMatchObject([{ eventId: b.email + "/shared" }, { eventId: a.email + "/shared" }]);
  const next = decodeCursor(first.result.cursor, "email.received")!;
  expect(next.a[a.sub].s).toEqual(["shared"]);
  expect(next.a[b.sub].s).toEqual(["shared"]);
  expect(await stub().pollEvents({ ...params, cursor: first.result.cursor })).toMatchObject({ result: { events: [] } });
});
