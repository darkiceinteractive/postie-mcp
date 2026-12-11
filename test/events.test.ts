import { abortAllDurableObjects, reset, runDurableObjectAlarm } from "cloudflare:test";
import { HttpResponse, http } from "msw";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { OWNER, fake, gmailMessage, installFake, useHandlers } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { seed, stub } from "./helpers";
import { readCapped, sign } from "../src/events";

const SECRET = `whsec_${btoa("0123456789abcdef0123456789abcdef")}`;
const SECRET_BYTES = new TextEncoder().encode("0123456789abcdef0123456789abcdef");
const HOOK = "https://hooks.test/postie";

const hook = {
  received: [] as { headers: Record<string, string>; body: string }[],
  echo: true,
  status: 200,
  reset() {
    this.received = [];
    this.echo = true;
    this.status = 200;
  },
};

useHandlers(
  http.post("https://hooks.test/*", async ({ request }) => {
    const body = await request.text();
    hook.received.push({ headers: Object.fromEntries(request.headers), body });
    const parsed = JSON.parse(body) as { type?: string; challenge?: string };
    if (parsed.type === "verification") return HttpResponse.json({ challenge: hook.echo ? parsed.challenge : "wrong" });
    return new HttpResponse(null, { status: hook.status });
  }),
);

const at = (msAgo: number) => new Date(Date.now() - msAgo).toUTCString();

function addGmail(email: string, id: string, subject: string, opts: { from?: string; labels?: string[]; msAgo?: number } = {}) {
  (fake.mailboxes[email] ??= []).push([
    gmailMessage({ id, threadId: `t-${id}`, from: opts.from ?? "Alice <alice@example.test>", to: email, subject, body: "hello", messageId: `<${id}@x>`, labels: opts.labels, date: at(opts.msAgo ?? 0) }),
  ]);
}

const poll = async (params: Record<string, unknown>) => {
  const out = (await stub().pollEvents(params)) as { result?: unknown; error?: unknown };
  if (out.error) throw new Error(JSON.stringify(out.error));
  return out.result as unknown as { events: { eventId: string; name: string; data: Record<string, string> }[]; cursor: string; truncated: boolean; hasMore: boolean; nextPollMs: number };
};

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  hook.reset();
  await reset();
  await abortAllDurableObjects();
});

describe("events/poll", () => {
  it("starts from now with no provider calls, then reports new inbox mail once", async () => {
    await seed("a@example.test");
    addGmail("a@example.test", "old", "Before the subscription", { msAgo: 60_000 });
    const first = await poll({ name: "email.received", arguments: {}, cursor: null });
    expect(first.events).toEqual([]);
    expect(first.nextPollMs).toBe(60_000);
    expect(fake.calls.filter((c) => c.kind === "gmail")).toHaveLength(0);

    addGmail("a@example.test", "m1", "Quote for the vet");
    const second = await poll({ name: "email.received", arguments: {}, cursor: first.cursor });
    expect(second.events.map((e) => e.data.subject)).toEqual(["Quote for the vet"]);
    expect(second.events[0]).toMatchObject({ eventId: "a@example.test/m1", name: "email.received", data: { account: "a", messageId: "m1", threadId: "t-m1", from: "Alice <alice@example.test>" } });

    const third = await poll({ name: "email.received", arguments: {}, cursor: second.cursor });
    expect(third.events).toEqual([]);
  });

  it("applies sender and subject filters, and keeps sent mail apart", async () => {
    await seed("a@example.test");
    const start = await poll({ name: "email.received", arguments: { from: "bob@" }, cursor: null });
    const sentStart = await poll({ name: "email.sent", arguments: {}, cursor: null });
    addGmail("a@example.test", "m1", "From Alice");
    addGmail("a@example.test", "m2", "From Bob", { from: "bob@example.test" });
    addGmail("a@example.test", "s1", "My reply", { labels: ["SENT"] });
    expect((await poll({ name: "email.received", arguments: { from: "bob@" }, cursor: start.cursor })).events.map((e) => e.data.messageId)).toEqual(["m2"]);
    expect((await poll({ name: "email.sent", arguments: {}, cursor: sentStart.cursor })).events.map((e) => e.data.messageId)).toEqual(["s1"]);
  });

  it("covers Microsoft accounts", async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await stub().upsertAccount({ sub: "ms:id-m@example.test", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: ["Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite", "User.Read", "offline_access"], provider: "microsoft" });
    const start = await poll({ name: "email.received", arguments: { account: "m" }, cursor: null });
    msFake.mailboxes["m@example.test"] = [msMessage({ id: "x1", conv: "c1", from: "Carol <carol@example.test>", to: "m@example.test", subject: "Invoice", body: "b", date: new Date().toISOString() })];
    const next = await poll({ name: "email.received", arguments: { account: "m" }, cursor: start.cursor });
    expect(next.events).toHaveLength(1);
    expect(next.events[0].data).toMatchObject({ account: "m", messageId: "x1", threadId: "c1", from: "Carol <carol@example.test>", subject: "Invoice" });
  });

  it("marks a cursor older than the replay window as truncated", async () => {
    await seed("a@example.test");
    const start = await poll({ name: "email.received", arguments: {}, cursor: null });
    const c = JSON.parse(atob(start.cursor.replace(/-/g, "+").replace(/_/g, "/")));
    for (const p of Object.values(c.a) as { w: number }[]) p.w -= 8 * 86_400_000;
    const old = btoa(JSON.stringify(c)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
    expect((await poll({ name: "email.received", arguments: {}, cursor: old })).truncated).toBe(true);
  });

  it("refuses unknown events and arguments", async () => {
    expect(await stub().pollEvents({ name: "email.deleted", cursor: null })).toMatchObject({ error: { code: -32023 } });
    expect(await stub().pollEvents({ name: "email.received", arguments: { body: "x" }, cursor: null })).toMatchObject({ error: { code: -32602 } });
  });
});

describe("events/subscribe (webhook)", () => {
  const params = (over: Record<string, unknown> = {}) => ({ name: "email.received", arguments: {}, delivery: { mode: "webhook", url: HOOK, secret: SECRET }, ...over });

  it("verifies the endpoint, then delivers signed events from the alarm", async () => {
    await seed("a@example.test");
    const sub = await stub().subscribeEvents(OWNER, params());
    expect("result" in sub).toBe(true);
    const r = (sub as { result: { id: string; refreshBefore: string; cursor: string } }).result;
    expect(r.id).toMatch(/^sub_[0-9a-f]{24}$/);
    expect(Date.parse(r.refreshBefore)).toBeGreaterThan(Date.now());
    expect(hook.received).toHaveLength(1);
    expect(JSON.parse(hook.received[0].body).type).toBe("verification");

    addGmail("a@example.test", "m1", "New lead");
    expect(await runDurableObjectAlarm(stub())).toBe(true);
    expect(hook.received).toHaveLength(2);
    const got = hook.received[1];
    const body = JSON.parse(got.body);
    expect(body).toMatchObject({ eventId: "a@example.test/m1", name: "email.received", data: { subject: "New lead" } });
    expect(typeof body.cursor).toBe("string");
    expect(got.headers["x-mcp-subscription-id"]).toBe(r.id);
    expect(got.headers["webhook-signature"]).toBe(await sign(SECRET_BYTES, got.headers["webhook-id"], Number(got.headers["webhook-timestamp"]), got.body));

    // Nothing new: nothing sent. The refresh is idempotent and reports delivery status.
    await runDurableObjectAlarm(stub());
    expect(hook.received).toHaveLength(2);
    const again = await stub().subscribeEvents(OWNER, params());
    expect((again as { result: { id: string; deliveryStatus: { active: boolean; lastError: null } } }).result).toMatchObject({ id: r.id, deliveryStatus: { active: true, lastError: null } });
    expect(hook.received).toHaveLength(2);

    expect(await stub().unsubscribeEvents(OWNER, params())).toEqual({ result: { resultType: "complete" } });
    expect(await stub().unsubscribeEvents(OWNER, params())).toMatchObject({ error: { code: -32023 } });
  });

  it("retries a failed delivery with the same webhook-id", async () => {
    await seed("a@example.test");
    await stub().subscribeEvents(OWNER, params());
    addGmail("a@example.test", "m1", "Retry me");
    hook.status = 500;
    await runDurableObjectAlarm(stub());
    hook.status = 200;
    await runDurableObjectAlarm(stub());
    const deliveries = hook.received.filter((h) => JSON.parse(h.body).eventId);
    expect(deliveries).toHaveLength(2);
    expect(deliveries[0].headers["webhook-id"]).toBe(deliveries[1].headers["webhook-id"]);
    const status = (await stub().subscribeEvents(OWNER, params())) as { result: { deliveryStatus: { lastError: string | null } } };
    expect(status.result.deliveryStatus.lastError).toBeNull();
  });

  it("refuses endpoints that fail the challenge, plain http, bad secrets and no principal", async () => {
    await seed("a@example.test");
    hook.echo = false;
    expect(await stub().subscribeEvents(OWNER, params())).toMatchObject({ error: { code: -32027, data: { reason: "challenge_failed" } } });
    expect(await stub().subscribeEvents(OWNER, params({ delivery: { url: "http://hooks.test/x", secret: SECRET } }))).toMatchObject({ error: { code: -32602 } });
    expect(await stub().subscribeEvents(OWNER, params({ delivery: { url: "https://10.0.0.1/x", secret: SECRET } }))).toMatchObject({ error: { code: -32602 } });
    expect(await stub().subscribeEvents(OWNER, params({ delivery: { url: HOOK, secret: "whsec_c2hvcnQ=" } }))).toMatchObject({ error: { code: -32602 } });
    expect(await stub().subscribeEvents("", params())).toMatchObject({ error: { code: -32024 } });
    expect(await stub().listEventSubscriptions()).toEqual([]);
  });

  it("grants no expiry only when asked, and clamps short TTLs", async () => {
    await seed("a@example.test");
    const forever = (await stub().subscribeEvents(OWNER, params({ ttlMs: null }))) as { result: { refreshBefore: string | null } };
    expect(forever.result.refreshBefore).toBeNull();
    const short = (await stub().subscribeEvents(OWNER, params({ arguments: { from: "x" }, ttlMs: 1000 }))) as { result: { refreshBefore: string } };
    expect(Date.parse(short.result.refreshBefore) - Date.now()).toBeGreaterThan(4 * 60_000);
  });

  it("does not retry a 410, and lets only the subscriber unsubscribe", async () => {
    await seed("a@example.test");
    await stub().subscribeEvents(OWNER, params());
    addGmail("a@example.test", "m1", "Gone");
    hook.status = 410;
    await runDurableObjectAlarm(stub());
    hook.status = 200;
    await runDurableObjectAlarm(stub());
    expect(hook.received.filter((h) => JSON.parse(h.body).eventId)).toHaveLength(1);
    expect(await stub().unsubscribeEvents("someone@example.test", params())).toMatchObject({ error: { code: -32023 } });
    expect(await stub().listEventSubscriptions()).toHaveLength(1);
  });

  it("signs with both secrets for a while after a rotation", async () => {
    await seed("a@example.test");
    await stub().subscribeEvents(OWNER, params());
    const NEW = `whsec_${btoa("ABCDEFGHIJKLMNOPQRSTUVWXYZ012345")}`;
    await stub().subscribeEvents(OWNER, params({ delivery: { mode: "webhook", url: HOOK, secret: NEW } }));
    addGmail("a@example.test", "m1", "Rotated");
    await runDurableObjectAlarm(stub());
    const got = hook.received.find((h) => JSON.parse(h.body).eventId)!;
    const sigs = got.headers["webhook-signature"].split(" ");
    expect(sigs).toHaveLength(2);
    expect(sigs).toContain(await sign(SECRET_BYTES, got.headers["webhook-id"], Number(got.headers["webhook-timestamp"]), got.body));
  });

  it("holds the place of an account that is switched off, and catches up when it is back", async () => {
    const a = await seed("a@example.test");
    await stub().subscribeEvents(OWNER, params());
    await stub().setSwitch(a.sub, { group: "read" }, false);
    addGmail("a@example.test", "m1", "While off");
    await runDurableObjectAlarm(stub());
    expect(hook.received.filter((h) => JSON.parse(h.body).eventId)).toHaveLength(0);
    expect(await stub().listEventSubscriptions()).toHaveLength(1);
    await stub().setSwitch(a.sub, { group: "read" }, true);
    await runDurableObjectAlarm(stub());
    expect(hook.received.filter((h) => JSON.parse(h.body).eventId).map((h) => JSON.parse(h.body).data.subject)).toEqual(["While off"]);
  });

  it("keeps one alarm round inside the subrequest budget across subscriptions", async () => {
    await seed("a@example.test");
    await seed("b@example.test");
    for (const from of ["x", "y", "z"]) await stub().subscribeEvents(OWNER, params({ arguments: { from } }));
    for (let i = 0; i < 15; i++) {
      addGmail("a@example.test", `a${i}`, `A ${i}`, { from: "x y z" });
      addGmail("b@example.test", `b${i}`, `B ${i}`, { from: "x y z" });
    }
    hook.reset();
    fake.calls = [];
    await runDurableObjectAlarm(stub());
    const used = fake.calls.length + hook.received.length;
    expect(used).toBeLessThanOrEqual(36);
    expect(hook.received.length).toBeGreaterThan(0);
    // Further rounds work through the rest, each event once per subscription.
    for (let i = 0; i < 20; i++) await runDurableObjectAlarm(stub());
    const ids = hook.received.map((h) => `${h.headers["x-mcp-subscription-id"]} ${JSON.parse(h.body).eventId}`);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.length).toBe(90);
  });
});

describe("events/poll bursts", () => {
  it("finds the oldest mail first when more than a page arrives at once", async () => {
    await seed("a@example.test");
    const start = await poll({ name: "email.received", arguments: {}, cursor: null });
    for (let i = 0; i < 120; i++) addGmail("a@example.test", `m${String(i).padStart(3, "0")}`, `Bulk ${i}`, { msAgo: -1000 - i * 1000 });
    const seen: string[] = [];
    let cursor = start.cursor;
    for (let round = 0; round < 30 && seen.length < 120; round++) {
      const r = await poll({ name: "email.received", arguments: {}, cursor });
      expect(r.truncated).toBe(false);
      seen.push(...r.events.map((e) => e.data.messageId));
      cursor = r.cursor;
    }
    expect(seen).toHaveLength(120);
    expect(new Set(seen).size).toBe(120);
    expect(seen.slice(0, 3)).toEqual(["m000", "m001", "m002"]);
  });

  it("never repeats Microsoft mail when a burst is worked through over several polls", async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await stub().upsertAccount({ sub: "ms:id-m@example.test", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: ["Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite", "User.Read", "offline_access"], provider: "microsoft" });
    const start = await poll({ name: "email.received", arguments: {}, cursor: null });
    const base = Date.now() + 1000;
    msFake.mailboxes["m@example.test"] = Array.from({ length: 25 }, (_, i) =>
      msMessage({ id: `x${String(i).padStart(2, "0")}`, conv: `c${i}`, from: "c@example.test", to: "m@example.test", subject: `S${i}`, body: "b", date: new Date(base + i * 1000).toISOString() }),
    );
    const seen: string[] = [];
    let cursor = start.cursor;
    for (let round = 0; round < 10; round++) {
      const r = await poll({ name: "email.received", arguments: {}, cursor, maxEvents: 7 });
      seen.push(...r.events.map((e) => e.data.messageId));
      cursor = r.cursor;
    }
    expect(seen).toHaveLength(25);
    expect(new Set(seen).size).toBe(25);
  });
});

describe("webhook cursor", () => {
  it("does not move the cursor clients see past events still waiting to be delivered", async () => {
    await seed("a@example.test");
    const params = { name: "email.received", arguments: {}, delivery: { mode: "webhook", url: HOOK, secret: SECRET } };
    const first = (await stub().subscribeEvents(OWNER, params)) as { result: { cursor: string } };
    addGmail("a@example.test", "m1", "Stuck");
    hook.status = 500;
    await runDurableObjectAlarm(stub());
    const during = (await stub().subscribeEvents(OWNER, params)) as { result: { cursor: string } };
    expect(during.result.cursor).toBe(first.result.cursor);
    hook.status = 200;
    await runDurableObjectAlarm(stub());
    const after = (await stub().subscribeEvents(OWNER, params)) as { result: { cursor: string } };
    expect(after.result.cursor).not.toBe(first.result.cursor);
    expect(hook.received.filter((h) => JSON.parse(h.body).eventId).length).toBe(2);
  });

  it("gets past more than a page of Microsoft mail it has already reported", async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await stub().upsertAccount({ sub: "ms:id-m@example.test", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: ["Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite", "User.Read", "offline_access"], provider: "microsoft" });
    let cursor = (await poll({ name: "email.received", arguments: {}, cursor: null })).cursor;
    const base = Date.now() + 1000;
    const box = (msFake.mailboxes["m@example.test"] = [] as ReturnType<typeof msMessage>[]);
    for (let i = 0; i < 120; i++) box.push(msMessage({ id: `x${String(i).padStart(3, "0")}`, conv: "c", from: "c@example.test", to: "m@example.test", subject: `S${i}`, body: "b", date: new Date(base + i).toISOString() }));
    const seen: string[] = [];
    for (let round = 0; round < 20; round++) {
      const r = await poll({ name: "email.received", arguments: {}, cursor });
      seen.push(...r.events.map((e) => e.data.messageId));
      cursor = r.cursor;
    }
    box.push(msMessage({ id: "late", conv: "c", from: "c@example.test", to: "m@example.test", subject: "Late", body: "b", date: new Date(base + 500).toISOString() }));
    for (let round = 0; round < 3; round++) {
      const r = await poll({ name: "email.received", arguments: {}, cursor });
      seen.push(...r.events.map((e) => e.data.messageId));
      cursor = r.cursor;
    }
    expect(new Set(seen).size).toBe(seen.length);
    expect(seen).toHaveLength(121);
  });
});


describe("readCapped", () => {
  const stream = (...parts: string[]) =>
    new ReadableStream<Uint8Array>({
      start(c) {
        for (const p of parts) c.enqueue(new TextEncoder().encode(p));
        c.close();
      },
    });

  it("returns the whole body when it fits", async () => {
    expect(await readCapped(stream("ab", "cd"), 4)).toEqual({ text: "abcd", over: false });
    expect(await readCapped(null, 4)).toEqual({ text: "", over: false });
  });

  it("stops at the limit across chunks and reports the overflow", async () => {
    expect(await readCapped(stream("abc", "def", "ghi"), 5)).toEqual({ text: "abcde", over: true });
  });
});
