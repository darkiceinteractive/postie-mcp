import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { HttpResponse, http } from "msw";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { decodeCursor } from "../src/events";
import type { RpcOut } from "../src/hub";
import { fake, gmailMessage, installFake, OWNER, useHandlers } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_BASE_SCOPES } from "../src/zoho";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake, zohoMessage } from "./fake-zoho";
import { seed, stub } from "./helpers";

const NAME = "email.received";
const HOOK = "https://rotation.test/events";
const BUDGET = 36;
// 34 calls a poll at 3 a mailbox: a token refresh, a listing and one message.
const PER_POLL = 11;
const delivered: { type?: string; data?: { messageId: string } }[] = [];

useHandlers(
  http.post(HOOK, async ({ request }) => {
    const body = (await request.json()) as { type?: string; challenge?: string; data?: { messageId: string } };
    if (body.type === "verification") return HttpResponse.json({ challenge: body.challenge });
    delivered.push(body);
    return new HttpResponse(null, { status: 204 });
  }),
);

type Poll = { events: { data: { messageId: string; accountEmail: string } }[]; cursor: string; hasMore: boolean; errors?: { account: string }[] };

async function poll(cursor: string | null, extra: Record<string, unknown> = {}): Promise<Poll> {
  const out = (await stub().pollEvents({ name: NAME, arguments: {}, cursor, ...extra })) as RpcOut;
  if ("error" in out) throw new Error(JSON.stringify(out.error));
  return out.result as unknown as Poll;
}

const address = (i: number) => `u${String(i).padStart(2, "0")}@example.test`;
const seedMany = async (n: number) => {
  for (let i = 0; i < n; i++) await seed(address(i));
  return Array.from({ length: n }, (_, i) => address(i));
};
const idOf = (email: string) => `m-${email.split("@")[0]}`;
let sequence = 0;
function put(email: string, id: string) {
  (fake.mailboxes[email] ??= []).push([
    gmailMessage({ id, threadId: `t-${id}`, from: "a@example.test", to: email, subject: id, body: "b", messageId: `<${id}@x>`, date: new Date(Date.now() + 1000 * ++sequence).toUTCString() }),
  ]);
}
const providerCalls = () => fake.calls.length + msFake.calls.length + zohoFake.calls.length;
const clearCalls = () => {
  for (const f of [fake, msFake, zohoFake]) f.calls.length = 0;
};
async function seedZoho(email: string, zuid: number) {
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  zohoFake.codes[email] = { zuid, email, scope: ZOHO_BASE_SCOPES.join(" ") };
  const out = await stub().linkZoho(email, "https://example.test/zoho/callback", ZOHO_BASE_SCOPES, "au");
  if ("error" in out) throw new Error(out.error);
}
const zohoPut = (email: string, id: string) =>
  zohoFake.mailboxes[email].messages.push(zohoMessage({ id, from: "c@example.test", to: email, subject: "S", body: "b", date: new Date(Date.now() + 1000).toISOString() }));
const listed = () => fake.calls.filter((c) => c.kind === "gmail" && c.path.startsWith("messages?")).map((c) => c.auth);

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  delivered.length = 0;
  await reset();
  await abortAllDurableObjects();
});

describe("events/poll with more mailboxes than one call can check", () => {
  it.each([12, 25, 60])("looks at each of %i mailboxes once per pass, inside the request budget", async (count) => {
    const boxes = await seedMany(count);
    let { cursor } = await poll(null);
    for (const b of boxes) put(b, idOf(b));
    const rounds = Math.ceil(count / PER_POLL);
    const seen: string[] = [];
    for (let round = 1; round <= rounds; round++) {
      fake.calls.length = 0;
      const r = await poll(cursor);
      expect(fake.calls.length).toBeLessThanOrEqual(BUDGET);
      expect(new Set(listed()).size).toBeGreaterThan(0);
      expect(r.cursor).not.toBe(cursor);
      // The last look of a pass tells the client to wait, so an idle server is not polled in a tight loop.
      expect(r.hasMore).toBe(round < rounds);
      seen.push(...r.events.map((e) => e.data.messageId));
      cursor = r.cursor;
    }
    expect(seen.sort()).toEqual(boxes.map((b) => idOf(b)).sort());

    fake.calls.length = 0;
    for (let round = 0; round < rounds; round++) cursor = (await poll(cursor)).cursor;
    expect(listed().sort()).toEqual([...boxes].sort());
  }, 60_000);

  it("keeps saying there is more while a mailbox seen earlier in the pass still has a backlog", async () => {
    const boxes = await seedMany(12);
    let { cursor } = await poll(null);
    for (let i = 0; i < 4; i++) put(boxes[0], `busy-${i}`);
    put(boxes[11], "quiet");
    const seen: string[] = [];
    let more = true;
    let rounds = 0;
    for (; more && rounds < 20; rounds++) {
      const r = await poll(cursor);
      seen.push(...r.events.map((e) => e.data.messageId));
      ({ cursor, hasMore: more } = r);
    }
    expect(more).toBe(false);
    expect(seen.sort()).toEqual(["busy-0", "busy-1", "busy-2", "busy-3", "quiet"]);
    expect(rounds).toBeLessThanOrEqual(8);
  });

  it("does not lose mail that maxEvents held back", async () => {
    const boxes = await seedMany(12);
    let { cursor } = await poll(null);
    for (const b of boxes) put(b, idOf(b));
    const seen: string[] = [];
    let more = true;
    for (let round = 0; more && round < 40; round++) {
      const r = await poll(cursor, { maxEvents: 1 });
      expect(r.events.length).toBeLessThanOrEqual(1);
      seen.push(...r.events.map((e) => e.data.messageId));
      ({ cursor, hasMore: more } = r);
    }
    expect(more).toBe(false);
    expect(seen.sort()).toEqual(boxes.map((b) => idOf(b)).sort());
  });

  it("moves past failing mailboxes and reports them", async () => {
    const boxes = await seedMany(25);
    let { cursor } = await poll(null);
    for (const b of boxes.slice(0, 12)) fake.gmailDown.add(b);
    for (const b of boxes) put(b, idOf(b));
    const seen: string[] = [];
    const failed: string[] = [];
    let more = true;
    let rounds = 0;
    for (; more && rounds < 10; rounds++) {
      const r = await poll(cursor);
      seen.push(...r.events.map((e) => e.data.messageId));
      failed.push(...(r.errors ?? []).map((e) => e.account));
      ({ cursor, hasMore: more } = r);
    }
    expect(rounds).toBe(3);
    expect(seen.sort()).toEqual(boxes.slice(12).map((b) => idOf(b)).sort());
    expect(failed).toHaveLength(12);
    fake.gmailDown.clear();
    for (let i = 0; i < 3; i++) {
      const r = await poll(cursor);
      seen.push(...r.events.map((e) => e.data.messageId));
      cursor = r.cursor;
    }
    expect(seen.sort()).toEqual(boxes.map((b) => idOf(b)).sort());
  });

  it("includes mailboxes linked or removed part way through a pass", async () => {
    const boxes = await seedMany(25);
    let { cursor } = await poll(null);
    cursor = (await poll(cursor)).cursor;
    await stub().removeAccount(`sub-${boxes[0]}`);
    await seed("late@example.test");
    // The next call gives the new mailbox its start position.
    for (let i = 0; i < 2; i++) cursor = (await poll(cursor)).cursor;
    expect(new Set(listed())).toEqual(new Set([...boxes, "late@example.test"]));
  });

  it("rotates Zoho mailboxes, inside the request budget", async () => {
    const boxes = Array.from({ length: 12 }, (_, i) => `z${i}@example.test`);
    for (const [i, b] of boxes.entries()) await seedZoho(b, 8_300_000 + i);
    let { cursor } = await poll(null);
    for (const [i, b] of boxes.entries()) zohoPut(b, String(500 + i));
    const seen: string[] = [];
    for (const more of [true, false]) {
      clearCalls();
      const r = await poll(cursor);
      expect(providerCalls()).toBeLessThanOrEqual(BUDGET);
      expect(r.errors).toBeUndefined();
      expect(r.hasMore).toBe(more);
      seen.push(...r.events.map((e) => e.data.accountEmail));
      cursor = r.cursor;
    }
    expect(seen.sort()).toEqual([...boxes].sort());
  });

  it("rotates Gmail, Microsoft and Zoho mailboxes together, inside the request budget", async () => {
    const gmail = await seedMany(8);
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    const ms = Array.from({ length: 8 }, (_, i) => `ms${i}@example.test`);
    for (const email of ms) await stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes: ["Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite", "User.Read", "offline_access"], provider: "microsoft" });
    const zoho = Array.from({ length: 4 }, (_, i) => `z${i}@example.test`);
    for (const [i, b] of zoho.entries()) await seedZoho(b, 8_300_000 + i);
    // A restart drops every cached token, so each mailbox also costs a refresh.
    await abortAllDurableObjects();
    let { cursor } = await poll(null);
    for (const b of gmail) put(b, idOf(b));
    for (const [i, b] of zoho.entries()) zohoPut(b, String(500 + i));
    for (const email of ms) msFake.mailboxes[email] = [msMessage({ id: `x-${email}`, conv: "c", from: "c@example.test", to: email, subject: "S", body: "b", date: new Date(Date.now() + 1000).toISOString() })];
    const seen: string[] = [];
    for (const more of [true, false]) {
      clearCalls();
      const r = await poll(cursor);
      expect(providerCalls()).toBeGreaterThan(0);
      expect(providerCalls()).toBeLessThanOrEqual(BUDGET);
      expect(r.hasMore).toBe(more);
      seen.push(...r.events.map((e) => e.data.accountEmail));
      cursor = r.cursor;
    }
    expect(seen.sort()).toEqual([...gmail, ...ms, ...zoho].sort());
  });

  it("leaves no rotation state in the cursor when every mailbox fits", async () => {
    await seedMany(11);
    const { cursor } = await poll(null);
    const r = await poll(cursor);
    expect(r.hasMore).toBe(false);
    expect(new Set(listed()).size).toBe(11);
    for (const p of Object.values(decodeCursor(r.cursor, NAME)!.a)) expect(Object.keys(p).sort()).toEqual(["f", "l", "s", "w"]);
  });

  it("ignores malformed rotation state in a cursor", async () => {
    await seedMany(12);
    const { cursor } = await poll(null);
    const raw = JSON.parse(atob(cursor.replace(/-/g, "+").replace(/_/g, "/")));
    for (const p of Object.values(raw.a) as Record<string, unknown>[]) Object.assign(p, { c: "9", m: { x: 1 } });
    const bad = btoa(JSON.stringify(raw)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
    const one = await poll(bad);
    expect(one.hasMore).toBe(true);
    expect((await poll(one.cursor)).hasMore).toBe(false);
    expect(new Set(listed()).size).toBe(12);
  });
});

describe("webhook delivery with more mailboxes than one round can check", () => {
  it("delivers mail from every mailbox and keeps its place across a restart", async () => {
    expect((env as { SUBREQUEST_BUDGET?: string }).SUBREQUEST_BUDGET).toBe("");
    const boxes = await seedMany(25);
    const sub = (await stub().subscribeEvents(OWNER, { name: NAME, arguments: {}, delivery: { mode: "webhook", url: HOOK, secret: `whsec_${btoa(crypto.randomUUID())}` } })) as RpcOut;
    expect(sub).toHaveProperty("result");
    for (const b of boxes) put(b, idOf(b));
    for (let round = 0; round < 24 && delivered.length < 25; round++) {
      await stub().runEvents();
      await abortAllDurableObjects();
    }
    expect(delivered.map((d) => d.data?.messageId).sort()).toEqual(boxes.map((b) => idOf(b)).sort());
    const errors = await runInDurableObject(stub(), (_, state) => state.storage.sql.exec("SELECT last_error FROM event_subs").toArray());
    expect(errors).toEqual([{ last_error: null }]);
  }, 60_000);
});
