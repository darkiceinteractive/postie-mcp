import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { HttpResponse, http } from "msw";
import { beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { CALENDAR_SCOPES } from "../src/calendar-tools";
import { decodeCursor, encodeCursor, DROP_AFTER_FAILING_MS, MAX_ATTEMPTS } from "../src/events";
import type { RpcOut } from "../src/hub";
import { fake, gmailMessage, installFake, OWNER, useHandlers } from "./fake-google";
import { seed, stub } from "./helpers";
import { ALL_SCOPES } from "./scopes";

const email = "source@example.test";
const url = "https://receiver.test/events";
const delivery = () => ({ url, mode: "webhook", secret: "whsec_" + btoa(crypto.randomUUID()) });
const mail = { name: "email.received", arguments: { account: "source" } };
const calendar = { name: "calendar.changed", arguments: {
  account: "source", calendar_id: "main", start: "2026-12-14T00:00:00Z", end: "2026-12-20T00:00:00Z",
} };
const delivered: { id: string | null; data: Record<string, unknown> }[] = [];
let status = 204;
let badChallenge = false;
let duringPost: (() => Promise<void>) | undefined;
useHandlers(http.post(url, async ({ request }) => {
  const data = await request.json() as Record<string, unknown>;
  if (data.type === "verification") return badChallenge ? HttpResponse.text("not json") : HttpResponse.json({ challenge: data.challenge });
  delivered.push({ id: request.headers.get("webhook-id"), data });
  await duringPost?.();
  return new HttpResponse(null, { status });
}));

beforeAll(installFake);
beforeEach(async () => {
  await reset();
  await abortAllDurableObjects();
  fake.reset();
  status = 204;
  badChallenge = false;
  duringPost = undefined;
  delivered.length = 0;
  await seed(email, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
  fake.calendars[email] = [{ id: "main", summary: "Calendar", timeZone: "UTC", accessRole: "owner", events: [] }];
});

async function subscribe(spec: typeof mail | typeof calendar = mail, extra: Record<string, unknown> = {}) {
  const response = await stub().subscribeEvents(OWNER, { ...spec, delivery: delivery(), ...extra }) as RpcOut;
  if ("error" in response) throw Error(response.error.message);
  return response.result;
}

function addMail() {
  fake.mailboxes[email] = [[gmailMessage({ id: "m1", threadId: "t1", subject: "Private invoice", body: "restricted",
    from: "other@example.test", to: email, messageId: "<m1@example.test>", date: new Date().toUTCString() })]];
}

describe("delivery boundaries", () => {
  it("retains the webhook identifier when the subscriber renews during an unacknowledged POST", async () => {
    await subscribe();
    addMail();
    status = 500;
    let renewed = false;
    duringPost = async () => {
      duringPost = undefined;
      await subscribe();
      renewed = true;
    };
    await stub().runEvents();
    expect(renewed).toBe(true);
    await abortAllDurableObjects();
    status = 204;
    await stub().runEvents();
    expect(delivered).toHaveLength(2);
    expect(delivered[1]).toEqual(delivered[0]);
    expect(await stub().listEventSubscriptions()).toMatchObject([{ pending: 0 }]);
  });

  it("stops an in-progress mail delivery when stored setup changes owner during signing", async () => {
    const vars = env as unknown as Record<string, string | undefined>;
    const owners = vars.OWNER_EMAILS;
    const setup = vars.SETUP_CODE;
    const config = { code: crypto.randomUUID(), ownerEmail: OWNER, clientId: "123456789-sample.apps.googleusercontent.com", clientSecret: crypto.randomUUID() };
    delete vars.OWNER_EMAILS;
    vars.SETUP_CODE = config.code;
    try {
      expect(await stub().saveSetup(config, true)).toMatchObject({ ok: true });
      await subscribe();
      addMail();
      const sign = crypto.subtle.sign.bind(crypto.subtle);
      let changed = false;
      const spy = vi.spyOn(crypto.subtle, "sign").mockImplementationOnce(async (...args) => {
        const result = await sign(...args);
        changed = "ok" in await stub().saveSetup({ ...config, ownerEmail: "next@example.test" }, true);
        return result;
      });
      try { await stub().runEvents(); } finally { spy.mockRestore(); }
      expect(changed).toBe(true);
      expect(delivered).toEqual([]);
      await stub().runEvents();
      expect(delivered.map(d => d.data.type)).toEqual(["terminated"]);
    } finally {
      if (owners === undefined) delete vars.OWNER_EMAILS;
      else vars.OWNER_EMAILS = owners;
      if (setup === undefined) delete vars.SETUP_CODE;
      else vars.SETUP_CODE = setup;
    }
  });

  it("requires a fresh named subscription when an old row cannot prove its original account", async () => {
    await subscribe();
    const other = encodeCursor({ v: 1, n: "email.received", a: { "sub-removed": { w: Date.now(), s: [] } } });
    await runInDurableObject(stub(), (_, state) => { state.storage.sql.exec("UPDATE event_subs SET mail_binding = NULL, cursor = ?", other); });
    addMail();
    await stub().runEvents();
    expect(delivered.map(d => d.data.type)).toEqual(["terminated"]);
    expect(fake.calls).toHaveLength(0);
    expect(await stub().listEventSubscriptions()).toEqual([]);
    expect(await subscribe()).toHaveProperty("id");
  });

  it("rechecks Read after asynchronous signing and before starting delivery", async () => {
    await subscribe();
    addMail();
    const sign = crypto.subtle.sign.bind(crypto.subtle);
    const spy = vi.spyOn(crypto.subtle, "sign").mockImplementationOnce(async (...args) => {
      const result = await sign(...args);
      await stub().setSwitch("sub-" + email, { group: "read" }, false);
      return result;
    });
    try {
      await stub().runEvents();
      expect(spy).toHaveBeenCalledOnce();
      expect((await stub().listAccounts())[0].groups.read).toBe(false);
      expect(delivered).toEqual([]);
    } finally { spy.mockRestore(); }
  });

  it("keeps duplicate message identifiers separate across different mailbox time windows", async () => {
    const other = await seed("second@example.test");
    const params = { name: "email.received", arguments: {} };
    const start = await stub().pollEvents(params) as RpcOut;
    if ("error" in start) throw Error(start.error.message);
    for (const [to, offset] of [[email, 360000], [other.email, 0]] as const) {
      fake.mailboxes[to] = [[gmailMessage({ id: "shared", threadId: "same", subject: to, body: "test", to,
        from: "a@example.test", messageId: "<shared@example.test>", date: new Date(Date.now() + offset).toUTCString() })]];
    }
    const first = await stub().pollEvents({ ...params, cursor: start.result.cursor }) as RpcOut;
    if ("error" in first) throw Error(first.error.message);
    expect(first.result.events).toHaveLength(2);
    const cursor = decodeCursor(first.result.cursor, "email.received")!;
    expect(cursor.a["sub-" + email].s).toEqual(["shared"]);
    expect(cursor.a[other.sub].s).toEqual(["shared"]);
    expect(await stub().pollEvents({ ...params, cursor: first.result.cursor })).toMatchObject({ result: { events: [] } });
  });

  it.each(["source", "default"])("never follows a reassigned %s subscription to another mailbox", async selector => {
    const other = await seed("other@example.test");
    const spec = { ...mail, arguments: { account: selector } };
    await subscribe(spec);
    if (selector === "source") {
      await stub().setAlias("sub-" + email, "original");
      await stub().setAlias(other.sub, selector);
    } else {
      await stub().setDefault(other.sub);
    }
    addMail();
    fake.mailboxes[other.email] = fake.mailboxes[email];
    await abortAllDurableObjects();
    await stub().runEvents();
    expect(fake.calls.filter(c => c.auth === other.email)).toHaveLength(0);
    expect(delivered.map(d => d.data.type)).toEqual(["terminated"]);
    expect(await stub().listEventSubscriptions()).toEqual([]);
  });

  it("rejects renewal after the named mailbox has been replaced", async () => {
    const sub = await subscribe();
    await stub().setAlias("sub-" + email, "renamed");
    await seed("source@other.test");
    expect(await stub().subscribeEvents(OWNER, { ...mail, delivery: delivery() })).toMatchObject({ error: { code: -32024 } });
    expect(await stub().listEventSubscriptions()).toMatchObject([{ id: sub.id }]);
  });

  it("keeps other mailbox positions out of named poll, subscription and tool cursors", async () => {
    await seed("other@example.test");
    const start = await stub().pollEvents(mail) as RpcOut;
    if ("error" in start) throw Error(start.error.message);
    const sub = await subscribe();
    const tool = await stub().callTool("check_new_mail", mail.arguments, "https://example.test");
    expect(tool.ok).toBe(true);
    for (const cursor of [start.result.cursor, sub.cursor, JSON.parse(tool.text).cursor]) {
      expect(Object.keys(decodeCursor(cursor, "email.received")!.a)).toEqual(["sub-" + email]);
    }
  });

  it.each([410, 413])("retains a rejected gap and pauses on HTTP %i", async rejection => {
    const sub = await subscribe();
    addMail();
    status = 503;
    for (let i = 0; i < MAX_ATTEMPTS; i++) await stub().runEvents();
    status = rejection;
    await stub().runEvents();
    await stub().runEvents();
    expect(delivered).toHaveLength(MAX_ATTEMPTS + 1);
    expect(await stub().listEventSubscriptions()).toMatchObject([{ active: false, pending: 1, lastError: expect.stringMatching(/gap/i) }]);
    expect(await subscribe()).toMatchObject({ cursor: sub.cursor });
    status = 204;
    await stub().runEvents();
    expect(delivered.at(-1)?.data).toEqual({ type: "gap", cursor: sub.cursor });
  });

  it("rejects a non-JSON verification response without retaining the subscription", async () => {
    badChallenge = true;
    expect(await stub().subscribeEvents(OWNER, { ...mail, delivery: delivery() })).toMatchObject({ error: { data: { reason: "challenge_failed" } } });
    expect(await stub().listEventSubscriptions()).toEqual([]);
    expect(delivered).toHaveLength(0);
  });

  it.each([mail, calendar])("deletes expired $name subscriptions before querying the provider", async spec => {
    await subscribe(spec);
    await runInDurableObject(stub(), (_, state) => { state.storage.sql.exec("UPDATE event_subs SET refresh_before = 1"); });
    const before = fake.calls.length;
    await stub().runEvents();
    expect(fake.calls).toHaveLength(before);
    expect(delivered).toEqual([]);
    expect(await stub().listEventSubscriptions()).toEqual([]);
  });

  it.each([mail, calendar])("terminates $name after owner access is lost, without sending the payload", async spec => {
    await subscribe(spec);
    addMail();
    await runInDurableObject(stub(), (_, state) => { state.storage.sql.exec("UPDATE event_subs SET principal = ?", "former@example.test"); });
    await stub().runEvents();
    expect(delivered.map(d => d.data)).toEqual([{ type: "terminated", error: { code: -32024, message: "Forbidden" } }]);
    expect(await stub().listEventSubscriptions()).toEqual([]);
  });

  it("terminates an unbounded subscription after a day of continuous failure", async () => {
    await subscribe(mail, { ttlMs: null });
    await runInDurableObject(stub(), (_, state) => {
      state.storage.sql.exec("UPDATE event_subs SET failed_since = ?, active = 0", Date.now() - DROP_AFTER_FAILING_MS - 1000);
    });
    await stub().runEvents();
    expect(delivered[0].data).toMatchObject({ type: "terminated", error: { message: "Delivery failed for too long" } });
    expect(await stub().listEventSubscriptions()).toEqual([]);
  });

  it("terminates a named mail subscription if its only account is removed", async () => {
    await subscribe();
    await stub().removeAccount("sub-" + email);
    await stub().runEvents();
    expect(delivered.map(d => d.data.type)).toEqual(["terminated"]);
    expect(await stub().listEventSubscriptions()).toEqual([]);
  });

  it("does not follow redirects or mislabel them as a client rejection", async () => {
    await subscribe();
    addMail();
    status = 302;
    await stub().runEvents();
    expect(delivered).toHaveLength(1);
    expect(await stub().listEventSubscriptions()).toMatchObject([{ lastError: "http_3xx", pending: 1 }]);
  });

  it("leaves an inactive subscription silent until explicitly renewed", async () => {
    const sub = await subscribe();
    addMail();
    status = 503;
    await stub().runEvents();
    await runInDurableObject(stub(), (_, state) => {
      state.storage.sql.exec("UPDATE event_subs SET failed_since = ?", Date.now() - 3_601_000);
    });
    await stub().runEvents();
    expect(await stub().listEventSubscriptions()).toMatchObject([{ active: false, pending: 1 }]);
    status = 204;
    await stub().runEvents();
    expect(delivered).toHaveLength(2);
    expect(await subscribe()).toMatchObject({ id: sub.id, deliveryStatus: { active: true } });
    await stub().runEvents();
    expect(delivered).toHaveLength(3);
    expect(new Set(delivered.map(d => d.id)).size).toBe(1);
  });

  it("notifies the receiver of a gap from the last confirmed mail cursor after retry exhaustion", async () => {
    const sub = await subscribe();
    addMail();
    status = 503;
    for (let i = 0; i < MAX_ATTEMPTS; i++) await stub().runEvents();
    expect(new Set(delivered.map(d => d.id)).size).toBe(1);
    expect(await stub().listEventSubscriptions()).toMatchObject([{ pending: 1 }]);
    await abortAllDurableObjects();
    status = 204;
    await stub().runEvents();
    const gap = delivered[MAX_ATTEMPTS];
    expect(gap.id).not.toBe(delivered[0].id);
    expect(gap.data).toEqual({ type: "gap", cursor: sub.cursor });
    const recovery = await stub().pollEvents({ ...mail, cursor: gap.data.cursor });
    expect(recovery).toMatchObject({ result: { events: [{ data: { messageId: "m1" } }] } });
    await stub().runEvents();
    expect(delivered).toHaveLength(MAX_ATTEMPTS + 1);
    expect(await stub().listEventSubscriptions()).toMatchObject([{ pending: 0, lastError: null }]);
  });

  it("pauses a failing gap notice until renewal and never loops back to the private message", async () => {
    await subscribe();
    addMail();
    status = 500;
    for (let i = 0; i < 2 * MAX_ATTEMPTS + 1; i++) await stub().runEvents();
    expect(delivered).toHaveLength(2 * MAX_ATTEMPTS);
    expect(delivered.slice(MAX_ATTEMPTS).every(d => d.data.type === "gap")).toBe(true);
    expect(await stub().listEventSubscriptions()).toMatchObject([{ pending: 1, active: false }]);
    await subscribe();
    status = 204;
    await stub().runEvents();
    expect(delivered.at(-1)?.id).toBe(delivered[MAX_ATTEMPTS].id);
    expect(await stub().listEventSubscriptions()).toMatchObject([{ pending: 0, active: true }]);
  });
});

describe("calendar renewal", () => {
  it.each([{ maxEvents: 0 }, { maxEvents: 1.5 }, { unsupported: true }])("rejects invalid poll options %j", async extra => {
    expect(await stub().pollEvents({ ...calendar, ...extra })).toMatchObject({ error: { code: -32602 } });
    expect(fake.calls).toHaveLength(0);
  });

  it("rejects another window's cursor before confirming delivery", async () => {
    const sub = await subscribe(calendar);
    const changed = { ...calendar, arguments: { ...calendar.arguments, end: "2026-12-19T00:00:00Z" } };
    expect(await stub().subscribeEvents(OWNER, { ...changed, delivery: delivery(), cursor: sub.cursor })).toMatchObject({ error: { code: -32602 } });
    expect(await stub().listEventSubscriptions()).toHaveLength(1);
  });

  it("keeps the confirmed cursor through a failed snapshot and resumes after recovery", async () => {
    const sub = await subscribe(calendar);
    const saved = fake.calendars[email];
    fake.calendars[email] = [];
    await stub().runEvents();
    expect(await stub().listEventSubscriptions()).toMatchObject([{ lastError: expect.stringMatching(/snapshot incomplete/) }]);
    expect(delivered).toHaveLength(0);
    expect(await stub().pollEvents({ ...calendar, cursor: sub.cursor })).toMatchObject({ error: { code: -32025 } });
    fake.calendars[email] = saved;
    expect(await subscribe(calendar, { cursor: sub.cursor })).toMatchObject({ id: sub.id, cursor: sub.cursor });
  });

  it("resumes a paused calendar delivery with the original id after rechecking permission", async () => {
    const sub = await subscribe(calendar);
    fake.calendars[email][0].events = [{ id: "event1", summary: "Private meeting",
      start: { dateTime: "2026-12-15T01:00:00Z" }, end: { dateTime: "2026-12-15T02:00:00Z" } }];
    status = 500;
    for (let i = 0; i <= MAX_ATTEMPTS; i++) await stub().runEvents();
    expect(delivered).toHaveLength(MAX_ATTEMPTS);
    expect(await stub().listEventSubscriptions()).toMatchObject([{ active: false, pending: 1 }]);
    status = 200;
    expect(await subscribe(calendar, { cursor: sub.cursor })).toMatchObject({ id: sub.id, cursor: sub.cursor });
    await stub().runEvents();
    expect(delivered).toHaveLength(MAX_ATTEMPTS + 1);
    expect(new Set(delivered.map(d => d.id)).size).toBe(1);
    expect(JSON.stringify(delivered)).not.toContain("Private meeting");
    expect(await stub().listEventSubscriptions()).toMatchObject([{ active: true, pending: 0 }]);
  });
});
