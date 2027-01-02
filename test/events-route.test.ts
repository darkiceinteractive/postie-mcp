import { abortAllDurableObjects, reset, runDurableObjectAlarm } from "cloudflare:test";
import { HttpResponse, http } from "msw";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, gmailMessage, installFake, useHandlers } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msEvent, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { bearer, rpc, send } from "./mcp-client";
import { CALENDAR_SCOPES, MS_CALENDAR_SCOPES, ZOHO_CALENDAR_SCOPES } from "../src/calendar-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { ZOHO_BASE_SCOPES } from "../src/zoho";
import { ALL_SCOPES } from "./scopes";
import { sign } from "../src/events";

const received: Record<string, unknown>[] = [];
const deliveries: { headers: Record<string, string>; body: string }[] = [];
let deliveryStatus = 204;
useHandlers(http.post("https://events.test/hook", async ({ request }) => {
  const text = await request.text();
  const body = JSON.parse(text) as Record<string, unknown>;
  received.push(body);
  if (body.type !== "verification") deliveries.push({ headers: Object.fromEntries(request.headers), body: text });
  return body.type === "verification" ? HttpResponse.json({ challenge: body.challenge }) : new HttpResponse(null, { status: deliveryStatus });
}));

beforeAll(installFake);
beforeEach(async () => { fake.reset(); msFake.reset(); zohoFake.reset(); received.length = 0; deliveries.length = 0; deliveryStatus = 204; await reset(); await abortAllDurableObjects(); });

describe("mail and calendar events through MCP routes", () => {
  async function calendarSource(provider: "google" | "microsoft" | "zoho") {
    const email = `${provider}@example.test`;
    if (provider === "google") {
      const account = await seed(email, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
      fake.calendars[email] = [{ id: "main", summary: "Calendar", accessRole: "owner", timeZone: "UTC", events: [] }];
      return { sub: account.sub, email, change: (title: string) => {
        fake.calendars[email][0].events = [{ id: "g-event", summary: title, start: { dateTime: "2026-12-15T01:00:00Z" }, end: { dateTime: "2026-12-15T02:00:00Z" } }];
      } };
    }
    if (provider === "microsoft") {
      await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
      const account = await stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes: [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.read, "offline_access"], provider: "microsoft" });
      msFake.events[email] = [];
      return { sub: account.sub, email, change: (title: string) => {
        msFake.events[email] = [msEvent({ id: "ms-event", subject: title, start: "2026-12-15T01:00:00Z", end: "2026-12-15T02:00:00Z" })];
      } };
    }
    await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
    const code = "calendar-test-code";
    zohoFake.codes[code] = { zuid: 8844001, email, scope: [...ZOHO_BASE_SCOPES, ZOHO_CALENDAR_SCOPES.events].join(" ") };
    const linked = await stub().linkZoho(code, "https://example.com/zoho/callback", ZOHO_BASE_SCOPES, "au");
    if ("error" in linked) throw new Error(linked.error);
    zohoFake.calendarEvents[email] = [];
    return { sub: linked.account.sub, email, change: (title: string) => {
      zohoFake.calendarEvents[email] = [{ uid: "zoho-event", title, isallday: false, dateandtime: { start: "20261215T010000Z", end: "20261215T020000Z", timezone: "UTC" } }];
    } };
  }

  it.each(["google", "microsoft", "zoho"] as const)("delivers signed %s calendar changes, retries with the same ID, and stops after unsubscribe", async provider => {
    const source = await calendarSource(provider);
    const token = await bearer();
    const secretBytes = new TextEncoder().encode("0123456789abcdef0123456789abcdef");
    const params = { name: "calendar.changed", arguments: { account: source.email, calendar_id: provider === "microsoft" ? "cal-main" : "main", start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" }, delivery: { mode: "webhook", url: "https://events.test/hook", secret: `whsec_${btoa("0123456789abcdef0123456789abcdef")}` } };
    const subscribed = (await rpc(token, "events/subscribe", params, "/mcp/calendar")).body;
    expect(subscribed.result.id).toMatch(/^sub_/);
    expect(received.some(body => body.type === "verification")).toBe(true);
    await runDurableObjectAlarm(stub());
    expect(deliveries).toHaveLength(0);
    source.change("Private calendar title");
    deliveryStatus = 500;
    await runDurableObjectAlarm(stub());
    expect(deliveries).toHaveLength(1);
    expect(JSON.parse(deliveries[0].body)).toMatchObject({ name: "calendar.changed", eventId: expect.any(String) });
    expect(deliveries[0].body).not.toContain("Private calendar title");
    expect(deliveries[0].headers["x-mcp-subscription-id"]).toBe(subscribed.result.id);
    expect(deliveries[0].headers["webhook-signature"]).toBe(await sign(secretBytes, deliveries[0].headers["webhook-id"], Number(deliveries[0].headers["webhook-timestamp"]), deliveries[0].body));
    deliveryStatus = 204;
    await runDurableObjectAlarm(stub());
    expect(deliveries).toHaveLength(2);
    expect(deliveries[1].headers["webhook-id"]).toBe(deliveries[0].headers["webhook-id"]);
    expect(JSON.parse(deliveries[1].body).eventId).toBe(JSON.parse(deliveries[0].body).eventId);
    expect((await rpc(token, "events/unsubscribe", params, "/mcp/calendar")).body.result.resultType).toBe("complete");
    source.change("After unsubscribe");
    await runDurableObjectAlarm(stub());
    expect(deliveries).toHaveLength(2);
  });

  it.each(["google", "microsoft", "zoho"] as const)("does not deliver a queued %s calendar change after permission is revoked", async provider => {
    const source = await calendarSource(provider);
    const token = await bearer();
    const params = { name: "calendar.changed", arguments: { account: source.email, calendar_id: provider === "microsoft" ? "cal-main" : "main", start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" }, delivery: { mode: "webhook", url: "https://events.test/hook", secret: `whsec_${btoa("0123456789abcdef0123456789abcdef")}` } };
    expect((await rpc(token, "events/subscribe", params, "/mcp/calendar")).body.result.id).toBeTruthy();
    await runDurableObjectAlarm(stub());
    source.change("Queued private title");
    deliveryStatus = 500;
    await runDurableObjectAlarm(stub());
    expect(deliveries).toHaveLength(1);
    await stub().setSwitch(source.sub, { tool: "list_events" }, false);
    deliveryStatus = 204;
    await runDurableObjectAlarm(stub());
    expect(deliveries).toHaveLength(1);
  });

  it.each(["/mcp", "/mcp/all", "/mcp/mail"])("discovers and polls Gmail and Microsoft once through %s", async path => {
    await seed("a@example.test");
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await stub().upsertAccount({ sub: "ms:id-m@example.test", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: ["Mail.ReadWrite", "User.Read", "offline_access"], provider: "microsoft" });
    const token = await bearer();
    const init = await rpc(token, "initialize", { protocolVersion: "2025-11-25", capabilities: {}, clientInfo: { name: "test", version: "1" } }, path);
    expect(init.body.result.capabilities.extensions).toHaveProperty("io.modelcontextprotocol/events");
    expect((await rpc(token, "events/list", {}, path)).body.result.events.map((e: { name: string }) => e.name)).toEqual(path === "/mcp/mail" ? ["email.received", "email.sent"] : ["email.received", "email.sent", "calendar.changed"]);
    const first = (await rpc(token, "events/poll", { name: "email.received", arguments: {} }, path)).body.result;
    fake.mailboxes["a@example.test"] = [[gmailMessage({ id: "g1", threadId: "tg1", from: "a@example.test", to: "a@example.test", subject: "Gmail", body: "body", messageId: "<g1@example.test>", date: new Date().toUTCString() })]];
    msFake.mailboxes["m@example.test"] = [msMessage({ id: "m1", conv: "tm1", from: "a@example.test", to: "m@example.test", subject: "Microsoft", body: "body", date: new Date().toISOString() })];
    const next = (await rpc(token, "events/poll", { name: "email.received", arguments: {}, cursor: first.cursor }, path)).body.result;
    expect(next.events.map((e: { data: { messageId: string } }) => e.data.messageId).sort()).toEqual(["g1", "m1"]);
    expect((await rpc(token, "events/poll", { name: "email.received", arguments: {}, cursor: next.cursor }, path)).body.result.events).toEqual([]);
  });

  it("gates both polling and queued webhook delivery, and keeps the fallback on its own switch", async () => {
    const account = await seed("a@example.test");
    const token = await bearer();
    const params = { name: "email.received", arguments: { account: "a" }, delivery: { mode: "webhook", url: "https://events.test/hook", secret: `whsec_${btoa("0123456789abcdef0123456789abcdef")}` } };
    const sub = await rpc(token, "events/subscribe", params, "/mcp/mail");
    expect(sub.body.result.id).toBeTruthy();
    await stub().setSwitch(account.sub, { tool: "search" }, false);
    expect((await rpc(token, "events/poll", { name: "email.received", arguments: { account: "a" } }, "/mcp/all")).body.error.code).toBe(-32024);
    fake.mailboxes["a@example.test"] = [[gmailMessage({ id: "g1", threadId: "tg1", from: "a@example.test", to: "a@example.test", subject: "Mail", body: "body", messageId: "<g1@example.test>", date: new Date().toUTCString() })]];
    await runDurableObjectAlarm(stub());
    expect(received.filter(e => e.eventId)).toHaveLength(0);
    expect((await rpc(token, "tools/call", { name: "check_new_mail", arguments: { account: "a" } }, "/mcp/mail")).body.result.isError).toBeFalsy();
    await stub().setSwitch(account.sub, { tool: "check_new_mail" }, false);
    expect((await rpc(token, "tools/call", { name: "check_new_mail", arguments: { account: "a" } }, "/mcp/mail")).body.result.isError).toBe(true);
    await stub().setSwitch(account.sub, { tool: "search" }, true);
    await runDurableObjectAlarm(stub());
    expect(received.filter(e => e.eventId)).toHaveLength(1);
    await runDurableObjectAlarm(stub());
    expect(received.filter(e => e.eventId)).toHaveLength(1);
  });

  it("stops a mail webhook when the client unsubscribes during the provider read", async () => {
    const email = "a@example.test";
    await seed(email);
    const token = await bearer();
    const params = { name: "email.received", arguments: { account: "a" }, delivery: { mode: "webhook", url: "https://events.test/hook", secret: `whsec_${btoa("0123456789abcdef0123456789abcdef")}` } };
    expect((await rpc(token, "events/subscribe", params, "/mcp/mail")).body.result.id).toBeTruthy();
    fake.mailboxes[email] = [[gmailMessage({ id: "g1", threadId: "tg1", from: email, to: email, subject: "Queued", body: "body", messageId: "<g1@example.test>", date: new Date().toUTCString() })]];
    let release!: () => void;
    fake.tokenGate = new Promise<void>(resolve => { release = resolve; });
    const scan = stub().runEvents();
    try {
      for (let i = 0; i < 100 && !fake.calls.some(c => c.kind === "token"); i++) await new Promise(resolve => setTimeout(resolve, 5));
      expect(fake.calls.some(c => c.kind === "token")).toBe(true);
      expect((await rpc(token, "events/unsubscribe", params, "/mcp/mail")).body.result.resultType).toBe("complete");
    } finally {
      release();
      await scan;
    }
    expect(deliveries).toHaveLength(0);
    expect(await stub().listEventSubscriptions()).toHaveLength(0);
  });

  it("denies event methods without authentication and on unrelated routes", async () => {
    const token = await bearer();
    for (const path of ["/mcp", "/mcp/all", "/mcp/mail"]) {
      expect((await send(path, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "events/list" }) })).status).toBe(401);
    }
    for (const path of ["/mcp/files", "/mcp/tasks", "/mcp/contacts", "/mcp/sheets", "/mcp/docs", "/mcp/slides", "/mcp/chat"]) {
      const init = await rpc(token, "initialize", { protocolVersion: "2025-11-25", capabilities: {}, clientInfo: { name: "test", version: "1" } }, path);
      expect(init.body.result.capabilities.extensions?.["io.modelcontextprotocol/events"]).toBeUndefined();
      for (const method of ["events/list", "events/poll", "events/subscribe", "events/unsubscribe"]) expect((await rpc(token, method, {}, path)).body.error.code).toBe(-32601);
      const tools = (await rpc(token, "tools/list", {}, path)).body.result.tools as { name: string }[];
      expect(tools.map(t => t.name)).not.toContain("check_new_mail");
    }
  });

  it("polls a bounded calendar snapshot, isolates routes and applies switches on each poll", async () => {
    const account = await seed("a@example.test", { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
    fake.calendars["a@example.test"] = [{ id: "cal", summary: "Calendar", accessRole: "owner", timeZone: "UTC", events: [] }];
    const token = await bearer();
    const args = { account: "a", calendar_id: "cal", start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" };
    const params = { name: "calendar.changed", arguments: args };
    const names = (await rpc(token, "events/list", {}, "/mcp/calendar")).body.result.events.map((e: { name: string }) => e.name);
    expect(names).toEqual(["calendar.changed"]);
    expect((await rpc(token, "events/poll", params, "/mcp/mail")).body.error.code).toBe(-32023);
    expect((await rpc(token, "events/poll", { name: "email.received" }, "/mcp/calendar")).body.error.code).toBe(-32023);
    expect((await rpc(token, "events/subscribe", params, "/mcp/calendar")).body.error.code).toBe(-32602);
    const first = (await rpc(token, "events/poll", params, "/mcp/calendar")).body.result;
    expect(first.events).toEqual([]);
    fake.calendars["a@example.test"][0].events.push({ id: "event1", summary: "Secret event", start: { dateTime: "2026-12-15T01:00:00Z" }, end: { dateTime: "2026-12-15T02:00:00Z" } });
    const added = (await rpc(token, "events/poll", { ...params, cursor: first.cursor }, "/mcp/calendar")).body.result;
    expect(added.events).toHaveLength(1);
    expect(JSON.stringify(added)).not.toContain("Secret event");
    const retry = (await rpc(token, "events/poll", { ...params, cursor: first.cursor }, "/mcp/calendar")).body.result;
    expect(retry.events[0].eventId).toBe(added.events[0].eventId);
    expect((await rpc(token, "events/poll", { ...params, cursor: added.cursor }, "/mcp/calendar")).body.result.events).toEqual([]);
    fake.calendars["a@example.test"][0].events[0].summary = "Edited";
    const edited = (await rpc(token, "events/poll", { ...params, cursor: added.cursor }, "/mcp/calendar")).body.result;
    expect(edited.events).toHaveLength(1);
    fake.calendars["a@example.test"][0].events = [];
    const removed = (await rpc(token, "events/poll", { ...params, cursor: edited.cursor }, "/mcp/calendar")).body.result;
    expect(removed.events).toHaveLength(1);
    fake.calendars["a@example.test"][0].events.push({ id: "event1", summary: "Secret event", start: { dateTime: "2026-12-15T01:00:00Z" }, end: { dateTime: "2026-12-15T02:00:00Z" } });
    const again = (await rpc(token, "events/poll", { ...params, cursor: removed.cursor }, "/mcp/calendar")).body.result;
    expect(again.events[0].eventId).not.toBe(added.events[0].eventId);
    expect((await rpc(token, "events/poll", { ...params, arguments: { ...args, calendar_id: "other" }, cursor: added.cursor }, "/mcp/calendar")).body.error.code).toBe(-32602);
    await stub().setSwitch(account.sub, { tool: "list_events" }, false);
    expect((await rpc(token, "events/poll", { ...params, cursor: again.cursor }, "/mcp/calendar")).body.error.code).toBe(-32024);
    expect(fake.calls.filter(c => c.kind === "calendar").every(c => c.method === "GET")).toBe(true);
  });

  it("polls Microsoft calendar changes through the route without repeating them", async () => {
    const email = "calendar-ms@example.test";
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    const account = await stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes: [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.read, "offline_access"], provider: "microsoft" });
    msFake.events[email] = [];
    const token = await bearer();
    const params = { name: "calendar.changed", arguments: { account: email, calendar_id: "cal-main", start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" } };
    const baseline = (await rpc(token, "events/poll", params, "/mcp/calendar")).body.result;
    expect(baseline.events).toEqual([]);
    msFake.events[email].push(msEvent({ id: "ms-event", subject: "Microsoft private title", start: "2026-12-15T01:00:00Z", end: "2026-12-15T02:00:00Z" }));
    const changed = (await rpc(token, "events/poll", { ...params, cursor: baseline.cursor }, "/mcp/calendar")).body.result;
    expect(changed.events).toHaveLength(1);
    expect(changed.events[0].name).toBe("calendar.changed");
    expect(JSON.stringify(changed)).not.toContain("Microsoft private title");
    expect((await rpc(token, "events/poll", { ...params, cursor: changed.cursor }, "/mcp/calendar")).body.result.events).toEqual([]);
    await stub().setSwitch(account.sub, { tool: "list_events" }, false);
    expect((await rpc(token, "events/poll", { ...params, cursor: changed.cursor }, "/mcp/calendar")).body.error.code).toBe(-32024);
    const reads = msFake.calls.filter(c => c.kind === "graph" && c.path.includes("calendarView"));
    expect(reads).toHaveLength(3);
    expect(reads.every(c => c.method === "GET")).toBe(true);
  });

  it("polls Zoho calendar changes through the route without repeating them", async () => {
    const email = "calendar-zoho@example.test", code = "calendar-code";
    await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
    zohoFake.codes[code] = { zuid: 8844001, email, scope: [...ZOHO_BASE_SCOPES, ZOHO_CALENDAR_SCOPES.events].join(" ") };
    const linked = await stub().linkZoho(code, "https://example.com/zoho/callback", ZOHO_BASE_SCOPES, "au");
    if ("error" in linked) throw new Error(linked.error);
    zohoFake.calendarEvents[email] = [];
    const token = await bearer();
    const params = { name: "calendar.changed", arguments: { account: email, calendar_id: "main", start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" } };
    const baseline = (await rpc(token, "events/poll", params, "/mcp/calendar")).body.result;
    expect(baseline.events).toEqual([]);
    zohoFake.calendarEvents[email].push({ uid: "zoho-event", title: "Zoho private title", isallday: false, dateandtime: { start: "20261215T010000Z", end: "20261215T020000Z", timezone: "UTC" } });
    const changed = (await rpc(token, "events/poll", { ...params, cursor: baseline.cursor }, "/mcp/calendar")).body.result;
    expect(changed.events).toHaveLength(1);
    expect(changed.events[0].name).toBe("calendar.changed");
    expect(JSON.stringify(changed)).not.toContain("Zoho private title");
    expect((await rpc(token, "events/poll", { ...params, cursor: changed.cursor }, "/mcp/calendar")).body.result.events).toEqual([]);
    await stub().setSwitch(linked.account.sub, { tool: "list_events" }, false);
    expect((await rpc(token, "events/poll", { ...params, cursor: changed.cursor }, "/mcp/calendar")).body.error.code).toBe(-32024);
    expect(zohoFake.serviceCalls.filter(c => c.path.includes("/events"))).toHaveLength(3);
  });
});
