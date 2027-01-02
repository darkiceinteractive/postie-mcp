// What ends, pauses or keeps an event webhook: the client's access, the owner, the account, the signing key and an upgrade.
import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { HttpResponse, http } from "msw";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { CALENDAR_SCOPES } from "../src/calendar-tools";
import { CalendarWatches } from "../src/calendar-watches";
import { encryptToken } from "../src/crypto";
import { encodeCursor, parseCallbackUrl, type AccountPos } from "../src/events";
import { OWNER, fake, gmailMessage, installFake, useHandlers } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { seed, stub } from "./helpers";
import { ORIGIN, authorize, go, rpc, send, uiLogin } from "./mcp-client";
import { ALL_SCOPES } from "./scopes";

const HOOK = "https://hooks.test/in?key=private-part";
const secretOf = (s: string) => `whsec_${btoa(s.padEnd(32, "x"))}`;
const DAY = 86_400_000;
const BOX = "a@example.test";
const vars = env as unknown as Record<string, string | undefined>;

type Got = { json: any; size: number; id: string | null };
const hook = {
  got: [] as Got[],
  status: 200,
  limit: Infinity,
  whileVerifying: async () => {},
  whileDelivering: async () => {},
  events() { return this.got.filter((g) => g.json.eventId); },
  subjects() { return this.events().map((g) => g.json.data.subject); },
  types() { return this.got.map((g) => g.json.type ?? "event"); },
};
useHandlers(http.post("https://hooks.test/*", async ({ request }) => {
  const body = await request.text();
  const json = JSON.parse(body);
  if (json.type === "verification") {
    await hook.whileVerifying();
    return HttpResponse.json({ challenge: json.challenge });
  }
  hook.got.push({ json, size: body.length, id: request.headers.get("webhook-id") });
  await hook.whileDelivering();
  return new HttpResponse(null, { status: body.length > hook.limit ? 413 : hook.status });
}));

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  hook.got = [];
  hook.status = 200;
  hook.limit = Infinity;
  hook.whileVerifying = hook.whileDelivering = async () => {};
  await reset();
  await abortAllDurableObjects();
});
afterEach(() => {
  vi.useRealTimers();
  delete vars.POSTIE_AREAS;
  vars.SUBREQUEST_BUDGET = "";
});

const clock = (t: number) => { vi.useFakeTimers({ toFake: ["Date"] }); vi.setSystemTime(t); };
function addMail(id: string, subject = id, when = Date.now(), email = BOX) {
  (fake.mailboxes[email] ??= []).push([gmailMessage({ id, threadId: `t-${id}`, from: "Alice <alice@example.test>", to: email, subject, body: "hello", messageId: `<${id}@x>`, date: new Date(when).toUTCString() })]);
}
const spec = (over: Record<string, unknown> = {}) => ({ name: "email.received", arguments: {}, delivery: { mode: "webhook", url: HOOK, secret: secretOf("a") }, ttlMs: null, ...over });
async function subscribe(over: Record<string, unknown> = {}) {
  const out = (await stub().subscribeEvents(OWNER, spec(over))) as any;
  if (out.error) throw new Error(JSON.stringify(out.error));
  return out.result as { id: string; cursor: string; deliveryStatus?: { lastError: string | null } };
}
const poll = async (params: Record<string, unknown>) => {
  const out = (await stub().pollEvents({ name: "email.received", ...params })) as any;
  if (out.error) throw new Error(JSON.stringify(out.error));
  return out.result as { events: any[]; cursor: string; truncated: boolean };
};
const list = () => stub().listEventSubscriptions();
const sql = (query: string, ...args: (string | number | null)[]) => runInDurableObject(stub(), (_i, state) => { state.storage.sql.exec(query, ...args); });
const form = (body: Record<string, string>) => send("/oauth/token", { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams(body) });
type Grant = { access_token: string; refresh_token: string; client_id: string };
async function revoke(g: Grant, token = g.refresh_token) {
  expect((await form({ token, client_id: g.client_id })).status).toBe(200);
}
async function clientSubscribes(g: Grant, over: Record<string, unknown> = {}) {
  const { body } = await rpc(g.access_token, "events/subscribe", spec(over));
  expect(body.error).toBeUndefined();
  return body.result.id as string;
}

describe("a client whose access has ended", () => {
  it("gets a terminated notice and no more mail once it is revoked", async () => {
    await seed(BOX);
    const g = await authorize();
    await clientSubscribes(g);
    await revoke(g);
    addMail("m1", "Sent after the client was disconnected");
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
    expect(await list()).toEqual([]);
  });

  it("keeps its webhook when it signs in again, which replaces the older grant, until the new grant goes too", async () => {
    await seed(BOX);
    const first = await authorize();
    await clientSubscribes(first);
    const second = await authorize(OWNER, "/mcp", first.client_id);
    await revoke(first);
    addMail("m1", "one");
    await stub().runEvents();
    expect(hook.subjects()).toEqual(["one"]);
    await revoke({ ...second, client_id: first.client_id });
    await stub().runEvents();
    expect(hook.types()).toEqual(["event", "terminated"]);
  });

  it("does not end the webhooks of another client, of an unknown client, or of one that gave up only an access token", async () => {
    await seed(BOX);
    const [gone, stays] = [await authorize(), await authorize()];
    await clientSubscribes(gone, { arguments: { from: "gone" } });
    const kept = await clientSubscribes(stays);
    const { id: unknown } = await subscribe({ arguments: { from: "alice" } });
    await revoke(gone);
    await revoke(stays, stays.access_token);
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
    expect((await list()).map((s) => s.id).sort()).toEqual([kept, unknown].sort());
  });

  it("ties an older subscription to its client when that client renews it", async () => {
    await seed(BOX);
    await subscribe();
    const g = await authorize();
    await clientSubscribes(g);
    await revoke(g);
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
  });

  it("is noticed when its grant expired by itself, on the second daily look that misses it", async () => {
    await seed(BOX);
    const g = await authorize();
    await clientSubscribes(g);
    const now = Date.now();
    clock(now);
    await stub().runEvents();
    for (const key of (await env.OAUTH_KV.list({ prefix: "grant:" })).keys) await env.OAUTH_KV.delete(key.name);
    await stub().runEvents();
    vi.setSystemTime(now + DAY + 60_000);
    await stub().runEvents();
    expect(hook.got).toEqual([]);
    vi.setSystemTime(now + DAY + 15 * 60_000);
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
  });

  it("is not looked for every minute while the list of grants cannot be read, and a first miss still counts afterwards", async () => {
    await seed(BOX);
    const g = await authorize();
    await clientSubscribes(g);
    const now = Date.now();
    clock(now);
    await stub().runEvents();
    for (const key of (await env.OAUTH_KV.list({ prefix: "grant:" })).keys) await env.OAUTH_KV.delete(key.name);
    vi.setSystemTime(now + DAY + 60_000);
    await stub().runEvents();
    let looks = 0;
    const swapKv = (kv: KVNamespace) => runInDurableObject(stub(), (hub) => {
      const own = hub as unknown as { env: Env };
      own.env = { ...own.env, OAUTH_KV: kv };
    });
    await swapKv({ list: async () => { looks++; throw new Error("KV list limit reached"); } } as unknown as KVNamespace);
    for (let minute = 15; minute < 75; minute++) {
      vi.setSystemTime(now + DAY + minute * 60_000);
      await stub().runEvents();
    }
    expect(looks).toBeGreaterThan(0);
    expect(looks).toBeLessThanOrEqual(6);
    expect(hook.got).toEqual([]);
    await swapKv(env.OAUTH_KV);
    vi.setSystemTime(now + DAY + 90 * 60_000);
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
  });

  it("gets no webhook when it is revoked while its new address is being checked", async () => {
    await seed(BOX);
    const [gone, stays] = [await authorize(), await authorize()];
    hook.whileVerifying = () => revoke(gone);
    const { body } = await rpc(gone.access_token, "events/subscribe", spec());
    expect(body.error).toMatchObject({ code: -32024, message: expect.stringContaining("no longer has access") });
    addMail("m1");
    await stub().runEvents();
    expect(hook.got).toEqual([]);
    expect(await list()).toEqual([]);
    await clientSubscribes(stays);
  });

  it("does not keep its webhook when it is revoked in the middle of a renewal", async () => {
    await seed(BOX);
    const g = await authorize();
    await clientSubscribes(g);
    const encrypt = crypto.subtle.encrypt.bind(crypto.subtle);
    let revoked = false;
    const spy = vi.spyOn(crypto.subtle, "encrypt").mockImplementation(async (...args) => {
      if (!revoked) {
        revoked = true;
        await revoke(g);
      }
      return encrypt(...args);
    });
    try {
      expect(await stub().subscribeEvents(OWNER, spec(), g.client_id)).toMatchObject({ error: { code: -32024 } });
    } finally { spy.mockRestore(); }
    expect(revoked).toBe(true);
    addMail("m1");
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
    expect(await list()).toEqual([]);
  });

  it("is found out in minutes when it was revoked just before its request arrived, without a look at every renewal", async () => {
    await seed(BOX);
    const g = await authorize();
    await revoke(g);
    const now = Date.now();
    clock(now);
    await stub().subscribeEvents(OWNER, spec(), g.client_id);
    let looks = 0;
    await runInDurableObject(stub(), (hub) => {
      const own = hub as unknown as { env: Env };
      const kv = { list: async (o: KVNamespaceListOptions) => { looks++; return env.OAUTH_KV.list(o); } };
      own.env = { ...own.env, OAUTH_KV: kv as unknown as KVNamespace };
    });
    for (let minute = 1; minute <= 25; minute++) {
      vi.setSystemTime(now + minute * 60_000);
      await stub().runEvents();
    }
    expect(hook.types()).toEqual(["terminated"]);
    expect(looks).toBe(2);

    const stays = await authorize();
    for (let minute = 30; minute <= 90; minute++) {
      vi.setSystemTime(now + minute * 60_000);
      await stub().subscribeEvents(OWNER, spec(), stays.client_id);
      await stub().runEvents();
    }
    expect(looks).toBeLessThanOrEqual(2 + 6);
    expect(await list()).toHaveLength(1);
  });

  it.each(["a first subscribe", "a renewal"])("is refused at once when it was revoked while %s was still arriving, also after a restart", async (kind) => {
    await seed(BOX);
    const g = await authorize();
    if (kind === "a renewal") await clientSubscribes(g);
    const text = JSON.stringify({ jsonrpc: "2.0", id: 1, method: "events/subscribe", params: spec() });
    const { readable, writable } = new TransformStream<Uint8Array, Uint8Array>();
    const writer = writable.getWriter(), bytes = new TextEncoder().encode(text);
    const arriving = send("/mcp", { method: "POST", headers: { authorization: `Bearer ${g.access_token}`, "content-type": "application/json", accept: "application/json, text/event-stream" }, body: readable, duplex: "half" } as RequestInit);
    await writer.write(bytes.slice(0, 20));
    await new Promise((r) => setTimeout(r, 100));
    await revoke(g);
    await abortAllDurableObjects();
    await writer.write(bytes.slice(20));
    await writer.close();
    expect(await (await arriving).text()).toMatch(/no longer has access/);
    addMail("m1");
    await stub().runEvents();
    expect(await list()).toEqual([]);
    expect(hook.types()).toEqual(kind === "a renewal" ? ["terminated"] : []);
  });

  it("keeps its webhooks when it signs in again just before the second look, and the list of grants is late", async () => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    const g = await authorize();
    await clientSubscribes(g);
    await clientSubscribes(g, { arguments: { from: "alice" } });
    for (const key of (await env.OAUTH_KV.list({ prefix: "grant:" })).keys) await env.OAUTH_KV.delete(key.name);
    vi.setSystemTime(now + 11 * 60_000);
    await stub().runEvents();
    await authorize(OWNER, "/mcp", g.client_id);
    let late = true;
    await runInDurableObject(stub(), (hub) => {
      const own = hub as unknown as { env: Env };
      const kv = { list: async (o: KVNamespaceListOptions) => late ? (late = false, { keys: [], list_complete: true }) : env.OAUTH_KV.list(o) };
      own.env = { ...own.env, OAUTH_KV: kv as unknown as KVNamespace };
    });
    for (const minute of [22, 33, 44]) {
      vi.setSystemTime(now + minute * 60_000);
      await stub().runEvents();
    }
    expect(late).toBe(false);
    expect(await list()).toHaveLength(2);
  });

  it("ends within half an hour when it gives up access while the list still shows a grant that was replaced", async () => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    const first = await authorize();
    await clientSubscribes(first);
    const [old] = (await env.OAUTH_KV.list<{ clientId: string }>({ prefix: "grant:" })).keys, value = await env.OAUTH_KV.get(old.name);
    const second = { ...await authorize(OWNER, "/mcp", first.client_id), client_id: first.client_id };
    await clientSubscribes(second);
    // A look is due half a minute after the client leaves, while the replaced grant can still be seen.
    vi.setSystemTime(now + 9.6 * 60_000);
    await env.OAUTH_KV.put(old.name, value!, { metadata: old.metadata });
    await revoke(second);
    vi.setSystemTime(now + 10.1 * 60_000);
    await stub().runEvents();
    await env.OAUTH_KV.delete(old.name);
    let minute = 11;
    for (; minute < 60 && (await list()).length; minute++) {
      vi.setSystemTime(now + minute * 60_000);
      await stub().runEvents();
    }
    expect(minute).toBeLessThan(33);
    expect(hook.types()).toEqual(["terminated"]);
  });

  // Answers from the store as it was, for as long as `stale` says.
  const lateStore = (stale: { get?: (name: string) => unknown; hide?: string }) => {
    const kv = env.OAUTH_KV, own = env as unknown as Record<string, unknown>;
    own.OAUTH_KV = new Proxy(kv, { get: (target, key) => {
      if (key === "get") return async (name: string, type: "json") => stale.get?.(name) ?? target.get(name, type);
      if (key === "list") return async (o: KVNamespaceListOptions) => {
        const page = await target.list(o);
        return { ...page, keys: page.keys.filter((k) => k.name !== stale.hide) };
      };
      const member = target[key as keyof KVNamespace];
      return typeof member === "function" ? member.bind(target) : member;
    } });
    return () => { own.OAUTH_KV = kv; };
  };

  it.each([[23, 0], [7.5, 3], [7.5, 9]])("ends within half an hour when it gives up access after %d minutes and the store still shows its grant for %d more", async (leaves, stale) => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    const g = await authorize();
    await clientSubscribes(g);
    const [grant] = (await env.OAUTH_KV.list<{ clientId: string }>({ prefix: "grant:" })).keys, value = await env.OAUTH_KV.get(grant.name), read = await env.OAUTH_KV.get(grant.name, "json");
    let minute = 1;
    const round = async () => {
      vi.setSystemTime(now + minute++ * 60_000);
      await stub().runEvents();
    };
    while (minute < leaves) await round();
    vi.setSystemTime(now + leaves * 60_000);
    const back = lateStore({ get: (name) => name === grant.name ? read : undefined });
    try {
      await revoke(g);
    } finally {
      back();
    }
    expect((await env.OAUTH_KV.list({ prefix: "grant:" })).keys).toEqual([]);
    if (stale) await env.OAUTH_KV.put(grant.name, value!, { metadata: grant.metadata });
    while (minute < leaves + stale) await round();
    await env.OAUTH_KV.delete(grant.name);
    while (minute < leaves + 60 && (await list()).length) await round();
    expect(minute).toBeLessThan(leaves + 33);
    expect(hook.types()).toEqual(["terminated"]);
  });

  it.each([[true, 1], [false, 0]])("that signed in again and gives up its older grant before the store lists the new one: the new grant is there %s", async (stays, left) => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    const first = await authorize();
    await clientSubscribes(first);
    const [old] = (await env.OAUTH_KV.list({ prefix: "grant:" })).keys, value = await env.OAUTH_KV.get(old.name, "json");
    const second = { ...await authorize(OWNER, "/mcp", first.client_id), client_id: first.client_id };
    const fresh = (await env.OAUTH_KV.list({ prefix: "grant:" })).keys.find((k) => k.name !== old.name)!;
    let asked = 0;
    // The old grant is seen once more, before the token is given up.
    const back = lateStore({ get: (name) => name === old.name && !asked++ ? value : undefined, hide: fresh.name });
    try {
      await revoke(first);
    } finally {
      back();
    }
    await stub().runEvents();
    expect(await list()).toHaveLength(1);
    if (!stays) await revoke(second);
    for (let minute = 1; minute <= 60; minute++) {
      vi.setSystemTime(now + minute * 60_000);
      await stub().runEvents();
    }
    expect(await list()).toHaveLength(left);
    expect(hook.types()).toEqual(stays ? [] : ["terminated"]);
  });

  it("is looked at once a day again when a webhook that was noted as missing is removed", async () => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    const [gone, stays] = [await authorize(), await authorize()];
    const id = await clientSubscribes(gone);
    await clientSubscribes(stays, { arguments: { from: "alice" } });
    const looks: number[] = [];
    await runInDurableObject(stub(), (hub) => {
      const own = hub as unknown as { env: Env };
      const kv = { list: async (o: KVNamespaceListOptions) => {
        looks.push(Math.round((Date.now() - now) / 60_000));
        const page = await env.OAUTH_KV.list<{ clientId: string }>(o);
        return { ...page, keys: page.keys.filter((k) => k.metadata?.clientId !== gone.client_id) };
      } };
      own.env = { ...own.env, OAUTH_KV: kv as unknown as KVNamespace };
    });
    for (let minute = 1; minute <= 120; minute++) {
      vi.setSystemTime(now + minute * 60_000);
      await stub().runEvents();
      if (looks.length === 1) await stub().removeEventSubscription(id);
    }
    expect(looks.length).toBeLessThanOrEqual(2);
    expect(await list()).toHaveLength(1);
  });

  it.each(["before the next look", "during the next look"])("keeps all its webhooks when it signs in again after a miss and renews one %s, and the list of grants is late", async (when) => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    const g = await authorize();
    await clientSubscribes(g);
    await clientSubscribes(g, { arguments: { from: "alice" } });
    for (const key of (await env.OAUTH_KV.list({ prefix: "grant:" })).keys) await env.OAUTH_KV.delete(key.name);
    vi.setSystemTime(now + 11 * 60_000);
    await stub().runEvents();
    vi.setSystemTime(now + 12 * 60_000);
    const back = await authorize(OWNER, "/mcp", g.client_id);
    if (when.startsWith("before")) await clientSubscribes(back);
    let late = true;
    await runInDurableObject(stub(), (hub) => {
      const own = hub as unknown as { env: Env };
      const kv = { list: async (o: KVNamespaceListOptions) => {
        if (!late) return env.OAUTH_KV.list(o);
        late = false;
        if (when.startsWith("during")) await (hub as unknown as ReturnType<typeof stub>).subscribeEvents(OWNER, spec(), g.client_id);
        return { keys: [], list_complete: true };
      } };
      own.env = { ...own.env, OAUTH_KV: kv as unknown as KVNamespace };
    });
    for (const minute of [23, 34, 45]) {
      vi.setSystemTime(now + minute * 60_000);
      await stub().runEvents();
    }
    expect(late).toBe(false);
    expect(await list()).toHaveLength(2);
    expect(hook.types()).toEqual([]);
  });
});

describe("the owner's list of webhooks", () => {
  const calendarSpec = { name: "calendar.changed", arguments: { account: "a", calendar_id: "main", start: "2026-12-14T00:00:00Z", end: "2026-12-20T00:00:00Z" } };

  it("shows each one without its secret or full address, and removes it with its calendar watch", async () => {
    await seed(BOX, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
    fake.calendars[BOX] = [{ id: "main", summary: "Calendar", timeZone: "UTC", accessRole: "owner", events: [] }];
    await subscribe({ arguments: { account: "a", from: "bank" }, ttlMs: DAY });
    const { id } = await subscribe(calendarSpec);
    await runInDurableObject(stub(), (_i, state) => { new CalendarWatches(state.storage); });
    await sql("INSERT INTO calendar_watch_listeners (local_id, shared_id, generation) VALUES (?, 'shared', 'g')", id);
    const { jar } = await uiLogin(OWNER);
    const text = await (await go(jar, "/api/state")).text();
    expect(JSON.parse(text).webhooks).toEqual([
      { id: expect.any(String), name: "email.received", arguments: { account: "a", from: "bank" }, accountEmail: BOX, host: "hooks.test", createdAt: expect.any(String), refreshBefore: expect.any(String), active: true, lastDeliveryAt: null, lastError: null },
      { id, name: "calendar.changed", arguments: calendarSpec.arguments, accountEmail: BOX, host: "hooks.test", createdAt: expect.any(String), refreshBefore: null, active: true, lastDeliveryAt: null, lastError: null },
    ]);
    for (const hidden of ["whsec_", "private-part", "/in?"]) expect(text).not.toContain(hidden);

    const remove = (headers: Record<string, string>, of = id) => go(jar, `/api/webhooks/${of}`, { method: "DELETE", headers });
    expect((await send(`/api/webhooks/${id}`, { method: "DELETE", headers: { origin: ORIGIN } })).status).toBe(401);
    expect((await remove({})).status).toBe(403);
    expect((await remove({ origin: "https://other.test" })).status).toBe(403);
    expect(await list()).toHaveLength(2);
    expect((await remove({ origin: ORIGIN }, "sub_000000000000000000000000")).status).toBe(404);
    expect((await remove({ origin: ORIGIN })).status).toBe(200);
    expect((await list()).map((s) => s.name)).toEqual(["email.received"]);
    expect(await runInDurableObject(stub(), (_i, state) => state.storage.sql.exec("SELECT * FROM calendar_watch_listeners").toArray())).toEqual([]);
  });
});

describe("a quiet mailbox", () => {
  it("is not reported as having skipped mail by a poll, by maxAgeMs or by a webhook", async () => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    await seed("busy@example.test");
    await subscribe();
    let cursor = (await poll({ cursor: null })).cursor;
    const truncated: number[] = [];
    for (let day = 1; day <= 9; day++) {
      vi.setSystemTime(now + day * DAY);
      addMail(`b${day}`, `day ${day}`, Date.now(), "busy@example.test");
      const r = await poll({ cursor });
      cursor = r.cursor;
      expect(r.events).toHaveLength(1);
      if (r.truncated) truncated.push(day);
      await stub().runEvents();
    }
    expect(truncated).toEqual([]);
    expect(hook.types().filter((t) => t !== "event")).toEqual([]);
    for (let minute = 1; minute <= 10; minute++) {
      vi.setSystemTime(now + 9 * DAY + minute * 60_000);
      const r = await poll({ cursor, maxAgeMs: 300_000 });
      cursor = r.cursor;
      expect(r.truncated).toBe(false);
    }
  });

  it("does not go on showing an account that could not be checked once it is checked again", async () => {
    await seed(BOX);
    await seed("b@example.test");
    await subscribe();
    fake.gmailDown.add(BOX);
    await stub().runEvents();
    expect(await list()).toMatchObject([{ lastError: "Could not check mail for: a" }]);
    fake.gmailDown.clear();
    await stub().runEvents();
    expect(await list()).toMatchObject([{ active: true, lastError: null }]);
    expect(hook.got).toEqual([]);
  });

  it("goes on naming an account that needs signing in, beside an error of the receiver", async () => {
    await seed(BOX);
    await seed("b@example.test");
    await subscribe();
    await sql("UPDATE accounts SET status = 'reauth_needed' WHERE email = ?", BOX);
    const errors: (string | null)[] = [];
    const round = async () => { await stub().runEvents(); errors.push((await list())[0].lastError); };
    await round();
    await round();
    hook.status = 500;
    addMail("m1", "m1", Date.now(), "b@example.test");
    await round();
    hook.status = 200;
    await round();
    await sql("UPDATE accounts SET status = 'ok'");
    await round();
    const named = "Could not check mail for: a";
    expect(errors).toEqual([named, named, `http_5xx. ${named}`, named, null]);
  });

  it("goes on showing it while other accounts have their turn", async () => {
    vars.SUBREQUEST_BUDGET = "30";
    for (let i = 1; i <= 14; i++) await seed(`m${i}@example.test`);
    await subscribe();
    fake.gmailDown.add("m3@example.test");
    const errors: (string | null)[] = [];
    const round = async () => { await stub().runEvents(); errors.push((await list())[0].lastError); };
    for (let i = 0; i < 6; i++) await round();
    const first = errors.findIndex(Boolean);
    expect(first).toBeGreaterThanOrEqual(0);
    expect(errors.slice(first)).toEqual(Array(6 - first).fill("Could not check mail for: m3"));
    fake.gmailDown.clear();
    for (let i = 0; i < 2; i++) await round();
    expect(errors.at(-1)).toBeNull();
  });

  it("still reports a gap after a week in which no look was complete", async () => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    const start = await poll({ cursor: null });
    vi.setSystemTime(now + DAY);
    fake.gmailDown.add(BOX);
    const failed = await poll({ cursor: start.cursor });
    vi.setSystemTime(now + 7.5 * DAY);
    fake.gmailDown.clear();
    expect((await poll({ cursor: failed.cursor })).truncated).toBe(true);
  });
});

describe("a pause that ends by itself", () => {
  const calendar = { name: "calendar.changed", arguments: { account: "a", calendar_id: "main", start: "2026-12-14T00:00:00Z", end: "2026-12-20T00:00:00Z" } };
  const watchCalendar = async () => {
    const a = await seed(BOX, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
    fake.calendars[BOX] = [{ id: "main", summary: "Calendar", timeZone: "UTC", accessRole: "owner", events: [] }];
    await subscribe(calendar);
    return a;
  };
  const change = () => fake.calendars[BOX][0].events!.push({ id: "e1", status: "confirmed", summary: "New", start: { dateTime: "2026-12-15T10:00:00Z" }, end: { dateTime: "2026-12-15T11:00:00Z" } } as any);

  it("a calendar webhook waits while its switch is off or a sign-in is needed, then reports the change", async () => {
    const a = await watchCalendar();
    await stub().setSwitch(a.sub, { group: "calendar" }, false);
    change();
    await stub().runEvents();
    expect(hook.got).toEqual([]);
    expect(await list()).toMatchObject([{ active: true, lastError: expect.stringMatching(/^Paused: .*off/) }]);
    await stub().setSwitch(a.sub, { group: "calendar" }, true);
    await sql("UPDATE accounts SET status = 'reauth_needed'");
    await stub().runEvents();
    expect(await list()).toMatchObject([{ active: true, lastError: expect.stringMatching(/^Paused: .*sign/) }]);
    await sql("UPDATE accounts SET status = 'ok'");
    await stub().runEvents();
    expect(hook.got.map((g) => g.json.name)).toEqual(["calendar.changed"]);
    expect(await list()).toMatchObject([{ active: true, lastError: null }]);
  });

  it.each(["removed", "replaced"])("a calendar webhook ends with the notice when its account is %s", async (how) => {
    const a = await watchCalendar();
    if (how === "removed") await stub().removeAccount(a.sub);
    else {
      await stub().setAlias(a.sub, "old");
      await seed("a@other.test", { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
    }
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
    expect(await list()).toEqual([]);
  });

  it.each(["its switch is off", "a sign-in is needed"])("a mail webhook on one account waits while %s, says so, and loses nothing", async (why) => {
    const a = await seed(BOX);
    const off = why.includes("switch");
    const now = Date.now();
    clock(now);
    await subscribe({ arguments: { account: "a" } });
    addMail("m1");
    hook.status = 500;
    await stub().runEvents();
    hook.status = 200;
    if (off) await stub().setSwitch(a.sub, { group: "read" }, false);
    else await sql("UPDATE accounts SET status = 'reauth_needed'");
    addMail("m2");
    await stub().runEvents();
    expect(hook.subjects()).toEqual(["m1"]);
    expect(await list()).toMatchObject([{ active: true, lastError: expect.stringMatching(off ? /^Paused: .*off/ : /^Paused: .*sign/) }]);
    vi.setSystemTime(now + 26 * 3_600_000);
    if (off) await stub().setSwitch(a.sub, { group: "read" }, true);
    else await sql("UPDATE accounts SET status = 'ok'");
    await stub().runEvents();
    await stub().runEvents();
    expect(hook.subjects()).toEqual(["m1", "m1", "m2"]);
    expect(hook.got[1].id).toBe(hook.got[0].id);
    expect(await list()).toMatchObject([{ active: true, lastError: null }]);
  });

  it("does not save a receiver that never answers, however often a calendar webhook pauses", { timeout: 120_000 }, async () => {
    const a = await watchCalendar(), now = Date.now();
    clock(now);
    change();
    hook.status = 500;
    let minute = 0;
    for (; minute < 40 * 60 && (await list()).length; minute += 5) {
      vi.setSystemTime(now + minute * 60_000);
      await stub().setSwitch(a.sub, { group: "calendar" }, minute % 25 !== 20);
      await stub().runEvents();
    }
    expect(minute / 60).toBeGreaterThan(24);
    expect(minute / 60).toBeLessThan(31);
    expect(hook.got.length).toBeLessThan(10);
  });

  it.each(["every account needs signing in", "one account is switched off and the other is quiet"])("on all accounts, one failed delivery does not end it after a day in which %s, and nothing is lost", async (what) => {
    const now = Date.now();
    clock(now);
    const a = await seed(BOX);
    if (what.startsWith("one")) await seed("b@example.test");
    await subscribe();
    addMail("m1");
    hook.status = 500;
    await stub().runEvents();
    hook.status = 200;
    if (what.startsWith("one")) await stub().setSwitch(a.sub, { group: "read" }, false);
    else await sql("UPDATE accounts SET status = 'reauth_needed'");
    for (let hour = 1; hour <= 30; hour++) {
      vi.setSystemTime(now + hour * 3_600_000);
      await stub().runEvents();
    }
    expect(hook.types()).toEqual(["event"]);
    if (what.startsWith("every")) expect(await list()).toMatchObject([{ active: true, lastError: "Paused: no account can be read. One or more need signing in again." }]);
    await stub().setSwitch(a.sub, { group: "read" }, true);
    await sql("UPDATE accounts SET status = 'ok'");
    await stub().runEvents();
    expect(hook.subjects()).toEqual(["m1", "m1"]);
    expect(new Set(hook.got.map((g) => g.id)).size).toBe(1);
  });

  it("a mail webhook says that Mail is not enabled on this server, and carries on when it is", async () => {
    await seed(BOX);
    await subscribe();
    vars.POSTIE_AREAS = "calendar";
    addMail("m1");
    await stub().runEvents();
    expect(await list()).toMatchObject([{ active: true, lastError: expect.stringContaining("Mail is not enabled on this server") }]);
    expect(hook.got).toEqual([]);
    delete vars.POSTIE_AREAS;
    await stub().runEvents();
    expect(hook.subjects()).toEqual(["m1"]);
    expect(await list()).toMatchObject([{ lastError: null }]);
  });
});

describe("a signing secret that cannot be read", () => {
  const spoil = () => sql("UPDATE event_subs SET secret = 'AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA', prev_secret = secret, prev_iv = iv, prev_until = ?", Date.now() + DAY);

  it("does not stop the client from subscribing again, and no mail is lost", async () => {
    await seed(BOX);
    await subscribe();
    await spoil();
    addMail("m1");
    await stub().runEvents();
    expect(hook.got).toEqual([]);
    expect(await subscribe()).toMatchObject({ deliveryStatus: { active: true, lastError: null } });
    await stub().runEvents();
    expect(hook.subjects()).toEqual(["m1"]);
  });

  it("pauses the webhook with a clear error and carries on when the key is back", async () => {
    await seed(BOX);
    await subscribe();
    const key = vars.TOKEN_KEY;
    addMail("m1");
    try {
      vars.TOKEN_KEY = btoa("another key of thirty two bytes!");
      await stub().runEvents();
      expect(await list()).toMatchObject([{ active: true, lastError: expect.stringMatching(/^Paused: .*TOKEN_KEY/) }]);
    } finally { vars.TOKEN_KEY = key; }
    await stub().runEvents();
    expect(hook.subjects()).toEqual(["m1"]);
    expect(await list()).toMatchObject([{ lastError: null }]);
  });

  it("does not end a webhook whose receiver failed just before a pause of over a day", async () => {
    const now = Date.now();
    clock(now);
    await seed(BOX);
    await subscribe();
    const key = vars.TOKEN_KEY;
    addMail("m1");
    hook.status = 500;
    await stub().runEvents();
    hook.status = 200;
    try {
      vars.TOKEN_KEY = btoa("another key of thirty two bytes!");
      vi.setSystemTime(now + 60_000);
      await stub().runEvents();
    } finally { vars.TOKEN_KEY = key; }
    vi.setSystemTime(now + 26 * 3_600_000);
    await stub().runEvents();
    expect(hook.types()).toEqual(["event", "event"]);
    expect(await list()).toMatchObject([{ active: true, lastError: null }]);
  });

  it("does not keep an expired webhook", async () => {
    await seed(BOX);
    await subscribe();
    await spoil();
    await sql("UPDATE event_subs SET refresh_before = 1");
    await stub().runEvents();
    expect(await list()).toEqual([]);
  });
});

describe("what a receiver is sent", () => {
  it("an event waiting for a retry is still delivered after its account is renamed, under the new name", async () => {
    const a = await seed(BOX);
    const b = await seed("b@example.test");
    await subscribe();
    addMail("m1");
    hook.status = 500;
    await stub().runEvents();
    await stub().setAlias(a.sub, "work");
    await stub().setAlias(b.sub, "a");
    hook.status = 200;
    await stub().runEvents();
    expect(hook.events().map((g) => [g.id, g.json.eventId, g.json.data.account])).toEqual([
      [hook.got[0].id, `${BOX}/m1`, "a"],
      [hook.got[0].id, `${BOX}/m1`, "work"],
    ]);
    expect(Object.keys(JSON.parse(atob(hook.got[1].json.cursor.replace(/-/g, "+").replace(/_/g, "/"))).a).sort()).toEqual([a.sub, b.sub].sort());
  });

  it("a message that leaves the inbox and comes back is reported once", async () => {
    await seed(BOX);
    const start = await poll({ cursor: null });
    addMail("m1");
    const first = await poll({ cursor: start.cursor });
    expect(first.events).toHaveLength(1);
    const message = fake.mailboxes[BOX][0][0];
    message.labelIds = [];
    const away = await poll({ cursor: first.cursor });
    message.labelIds = ["INBOX"];
    expect((await poll({ cursor: away.cursor })).events).toEqual([]);
  });

  it("a burst on busy Outlook accounts stays under a 100 KB body limit, gap notices included", { timeout: 120_000 }, async () => {
    hook.limit = 102_400;
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    const boxes = ["m@example.test", "n@example.test"];
    for (const email of boxes) await stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes: ["Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite", "User.Read", "offline_access"], provider: "microsoft" });
    await subscribe();
    const now = Date.now();
    // Graph message ids are about 150 characters.
    const seen = (email: string) => Array.from({ length: 480 }, (_, i) => `${email}${i}`.padEnd(152, "Q"));
    const a = Object.fromEntries(boxes.map((email): [string, AccountPos] => [`ms:id-${email}`, { w: now, s: seen(email), f: now - 2000 }]));
    const cursor = encodeCursor({ v: 1, n: "email.received", a });
    expect(cursor.length).toBeGreaterThan(hook.limit);
    await sql("UPDATE event_subs SET cursor = ?, next_cursor = NULL", cursor);
    for (const email of boxes) msFake.mailboxes[email] = [msMessage({ id: `new-${email}`, conv: "c", from: "x@example.test", to: email, subject: email, body: "b", date: new Date(now + 1000).toISOString() })];
    hook.status = 500;
    for (let i = 0; i < 5; i++) await stub().runEvents();
    hook.status = 200;
    await stub().runEvents();
    const gap = hook.got.find((g) => g.json.type === "gap")!;
    expect(Math.max(...hook.got.map((g) => g.size))).toBeLessThan(hook.limit);
    expect((await poll({ cursor: gap.json.cursor })).events.map((e) => e.data.subject).sort()).toEqual(boxes);
  });

  it("an endpoint that answers 410 to a message shows an error until a delivery succeeds", async () => {
    await seed(BOX);
    await subscribe();
    addMail("m1");
    hook.status = 410;
    await stub().runEvents();
    await stub().runEvents();
    expect(await list()).toMatchObject([{ active: true, pending: 0, lastError: expect.stringMatching(/rejected a message/) }]);
    addMail("m2");
    hook.status = 200;
    await stub().runEvents();
    expect(await list()).toMatchObject([{ lastError: null }]);
    expect(hook.subjects()).toEqual(["m1", "m2"]);
  });

  it("a rejected message still shows after a renewal in the middle, after a pause, and beside a later failure", async () => {
    const a = await seed(BOX);
    await subscribe();
    addMail("m1");
    hook.status = 413;
    hook.whileDelivering = async () => { hook.whileDelivering = async () => {}; await subscribe({ delivery: { mode: "webhook", url: HOOK, secret: secretOf("b") } }); };
    await stub().runEvents();
    expect(await list()).toMatchObject([{ pending: 0, lastError: expect.stringMatching(/rejected a message/) }]);
    // Nor does a pause clear it.
    await stub().setSwitch(a.sub, { group: "read" }, false);
    await stub().runEvents();
    expect(await list()).toMatchObject([{ lastError: expect.stringMatching(/^Paused/) }]);
    await stub().setSwitch(a.sub, { group: "read" }, true);
    await stub().runEvents();
    expect(await list()).toMatchObject([{ lastError: expect.stringMatching(/rejected a message/) }]);
    addMail("m2");
    hook.status = 500;
    await stub().runEvents();
    expect(await list()).toMatchObject([{ pending: 1, lastError: expect.stringMatching(/^http_5xx .*rejected a message/) }]);
    hook.status = 200;
    await stub().runEvents();
    expect(await list()).toMatchObject([{ pending: 0, lastError: null }]);
  });

  it("a gap notice for a message that failed five times waits until its account can be read, and leads to that message", async () => {
    const a = await seed(BOX);
    await seed("b@example.test");
    await subscribe();
    addMail("m1");
    hook.status = 500;
    for (let i = 0; i < 5; i++) await stub().runEvents();
    hook.status = 200;
    await stub().setSwitch(a.sub, { group: "read" }, false);
    await stub().runEvents();
    expect(hook.types()).not.toContain("gap");
    await stub().setSwitch(a.sub, { group: "read" }, true);
    await stub().runEvents();
    const gap = hook.got.find((g) => g.json.type === "gap")!;
    expect((await poll({ arguments: {}, cursor: gap.json.cursor })).events.map((e) => e.data.subject)).toEqual(["m1"]);
  });

  it("the answer to a renewal leaves out the position of an account that is switched off", async () => {
    const a = await seed(BOX), b = await seed("b@example.test");
    await subscribe();
    addMail("m1");
    await stub().runEvents();
    await stub().setSwitch(a.sub, { group: "read" }, false);
    const { cursor } = await subscribe();
    expect(Object.keys(JSON.parse(atob(cursor.replace(/-/g, "+").replace(/_/g, "/"))).a)).toEqual([b.sub]);
  });

  it("no callback address may be a private name with a trailing dot", () => {
    for (const host of ["localhost.", "app.localhost.", "printer.local.", "metadata.google.internal.", "localhost.."]) {
      expect(() => parseCallbackUrl(`https://${host}/x`), host).toThrow(/public address/);
    }
    expect(parseCallbackUrl("https://hooks.test./x")).toBe("https://hooks.test./x");
  });
});

describe("a webhook on one account that version 0.2.2 set up", () => {
  // 0.2.2 gave every linked account a position two seconds after its start and moved only the ones it read.
  const untouched = (now: number): AccountPos => ({ w: now, s: [], f: now - 2000 });
  async function write(selector: string, positions: Record<string, AccountPos>) {
    const id = "sub_0123456789abcdef01234567";
    const sealed = await encryptToken(vars.TOKEN_KEY, secretOf("a"), `event-sub:${id}`);
    const cursor = encodeCursor({ v: 1, n: "email.received", a: positions });
    await runInDurableObject(stub(), (_i, state) => {
      state.storage.sql.exec("DROP TABLE event_subs");
      state.storage.sql.exec("CREATE TABLE event_subs (id TEXT PRIMARY KEY, principal TEXT NOT NULL, url TEXT NOT NULL, name TEXT NOT NULL, args TEXT NOT NULL, secret TEXT NOT NULL, iv TEXT NOT NULL, key_version INTEGER NOT NULL, prev_secret TEXT, prev_iv TEXT, prev_key_version INTEGER, prev_until INTEGER, refresh_before INTEGER, cursor TEXT NOT NULL, next_cursor TEXT, pending TEXT NOT NULL, active INTEGER NOT NULL, last_delivery_at INTEGER, last_error TEXT, failed_since INTEGER, created_at INTEGER NOT NULL)");
      state.storage.sql.exec(
        `INSERT INTO event_subs (id, principal, url, name, args, secret, iv, key_version, refresh_before, cursor, next_cursor, pending, active, last_delivery_at, last_error, failed_since, created_at)
         VALUES (?,?,?,?,?,?,?,?,NULL,?,?,'[]',1,NULL,NULL,NULL,?)`,
        id, OWNER, HOOK, "email.received", JSON.stringify({ account: selector }), sealed.ciphertext, sealed.iv, sealed.keyVersion, cursor, cursor, Date.now(),
      );
    });
    await abortAllDurableObjects();
  }

  it.each(["a", BOX, "default"])("carries on for %s without a break", async (selector) => {
    const a = await seed(BOX);
    const b = await seed("b@example.test");
    const now = Date.now();
    await write(selector, { [a.sub]: untouched(now), [b.sub]: untouched(now) });
    addMail("m1", "between");
    addMail("m2", "not this one", now, "b@example.test");
    await stub().runEvents();
    expect(hook.types()).toEqual(["event"]);
    expect(hook.subjects()).toEqual(["between"]);
    // From here on it is tied to that account.
    if (selector === "default") {
      await stub().setDefault(b.sub);
      await stub().runEvents();
      expect(hook.types()).toEqual(["event", "terminated"]);
    }
  });

  it("can be renewed before the first round", async () => {
    const a = await seed(BOX);
    const now = Date.now();
    const id = (await subscribe({ arguments: { account: "a" } })).id;
    await write("a", { [a.sub]: untouched(now) });
    const sealed = await encryptToken(vars.TOKEN_KEY, secretOf("a"), `event-sub:${id}`);
    await sql("UPDATE event_subs SET id = ?, secret = ?, iv = ?", id, sealed.ciphertext, sealed.iv);
    addMail("m1", "between");
    expect(await subscribe({ arguments: { account: "a" } })).toMatchObject({ id });
    await stub().runEvents();
    expect(hook.subjects()).toEqual(["between"]);
  });

  it("ends with the notice when its name now means another account", async () => {
    const a = await seed(BOX);
    const b = await seed("b@example.test");
    const now = Date.now();
    // Linked after the last look, under the name the webhook uses.
    await write("a", { "sub-gone": { w: now, s: ["x"], f: now - DAY } });
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
    // Known to the cursor, but another account is the one it was reading.
    hook.got = [];
    await write("a", { [a.sub]: untouched(now), [b.sub]: { w: now, s: ["x"], f: now - DAY } });
    addMail("m1");
    await stub().runEvents();
    expect(hook.types()).toEqual(["terminated"]);
    expect(await list()).toEqual([]);
  });
});
