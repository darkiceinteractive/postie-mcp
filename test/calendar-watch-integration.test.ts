import { abortAllDurableObjects, reset, runDurableObjectAlarm, runInDurableObject } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { HttpResponse, http } from "msw";
import { afterAll, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { CALENDAR_SCOPES, MS_CALENDAR_SCOPES } from "../src/calendar-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { fake, installFake, registerGoogleArea, useHandlers } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msEvent, msFake } from "./fake-microsoft";
import { seed, stub } from "./helpers";
import { bearer, rpc, send } from "./mcp-client";
import { ALL_SCOPES } from "./scopes";

const vars = env as unknown as Record<string, string | undefined>;
const saved = { CALENDAR_PUSH: vars.CALENDAR_PUSH, PUBLIC_URL: vars.PUBLIC_URL };
let registration: { id: string; token: string; address: string; expiration: string } | undefined;
let graphRegistration: { clientState: string; notificationUrl: string; resource: string; expirationDateTime: string } | undefined;
const delivered: Record<string, unknown>[] = [];

registerGoogleArea(http.post("https://gapi.test/calendar/v3/calendars/:calendar/events/watch", async ({ request }) => {
  registration = await request.json() as typeof registration;
  if (!registration) return new HttpResponse(null, { status: 400 });
  return HttpResponse.json({ id: registration.id, resourceId: "fake-resource", expiration: registration.expiration });
}));
registerGoogleArea(http.post("https://graph.test/v1.0/subscriptions", async ({ request }) => {
  graphRegistration = await request.json() as typeof graphRegistration;
  return HttpResponse.json({ id: "graph-watch", expirationDateTime: graphRegistration!.expirationDateTime });
}));
useHandlers(http.post("https://watch-events.test/hook", async ({ request }) => {
  const body = await request.json() as Record<string, unknown>;
  if (body.type === "verification") return HttpResponse.json({ challenge: body.challenge });
  delivered.push(body);
  return new HttpResponse(null, { status: 204 });
}));

beforeAll(() => { installFake(); });
beforeEach(async () => {
  fake.reset(); msFake.reset(); registration = undefined; graphRegistration = undefined; delivered.length = 0;
  await reset(); await abortAllDurableObjects();
  vars.CALENDAR_PUSH = "1"; vars.PUBLIC_URL = "https://example.com";
});
afterAll(() => {
  for (const [key, value] of Object.entries(saved)) if (value === undefined) delete vars[key]; else vars[key] = value;
});

const postHint = (token: string, resource = "fake-resource") => send("/hooks/calendar/google", { method: "POST", headers: {
  "x-goog-channel-id": registration!.id, "x-goog-channel-token": token, "x-goog-resource-id": resource,
  "x-goog-resource-state": "exists", "x-goog-message-number": "2",
} });

describe("calendar watch routing", () => {
  it("validates Graph callbacks and wakes only the selected account", async () => {
    const email = "graph-watch@example.test", other = "other@example.test";
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    const account = await stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes: [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.read, "offline_access"], provider: "microsoft" });
    msFake.events[email] = [];
    await seed(other, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
    fake.calendars[other] = [{ id: "main", summary: "Other", accessRole: "owner", timeZone: "UTC", events: [] }];
    const token = await bearer();
    const args = { start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" };
    const delivery = { mode: "webhook", url: "https://watch-events.test/hook", secret: `whsec_${btoa("0123456789abcdef0123456789abcdef")}` };
    for (const [address, calendar] of [[email, "cal-main"], [other, "main"]]) {
      expect((await rpc(token, "events/subscribe", { name: "calendar.changed", arguments: { account: address, calendar_id: calendar, ...args }, delivery }, "/mcp/calendar")).body.result.id).toBeTruthy();
    }
    await runDurableObjectAlarm(stub());
    await runDurableObjectAlarm(stub());
    expect(graphRegistration).toMatchObject({ notificationUrl: "https://example.com/hooks/calendar/microsoft", resource: "/me/events" });
    const validation = await send("/hooks/calendar/microsoft?validationToken=hello%2Bworld", { method: "POST" });
    expect(validation.status).toBe(200);
    expect(await validation.text()).toBe("hello+world");
    const hint = (clientState: string) => send("/hooks/calendar/microsoft", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ value: [{ subscriptionId: "graph-watch", clientState }] }) });
    const distant = Date.now() + 60 * 60_000;
    await runInDurableObject(stub(), (_instance, state) => state.storage.setAlarm(distant));
    expect((await hint("wrong")).status).toBe(403);
    expect(await runInDurableObject(stub(), (_instance, state) => state.storage.getAlarm())).toBe(distant);
    msFake.events[email] = [msEvent({ id: "graph-event", subject: "Private Graph event", start: "2026-12-15T01:00:00Z", end: "2026-12-15T02:00:00Z" })];
    fake.calls.length = 0; msFake.calls.length = 0;
    expect((await hint(graphRegistration!.clientState)).status).toBe(202);
    expect((await runInDurableObject(stub(), (_instance, state) => state.storage.getAlarm()))!).toBeLessThan(distant);
    await runDurableObjectAlarm(stub());
    expect(delivered).toHaveLength(1);
    expect(delivered[0].name).toBe("calendar.changed");
    expect(JSON.stringify(delivered)).not.toContain("Private Graph event");
    expect(msFake.calls.some(call => call.kind === "graph" && call.path.includes("calendarView") && call.mailbox === email)).toBe(true);
    expect(fake.calls.filter(call => call.kind === "calendar" && call.auth === other)).toHaveLength(0);
    await stub().setSwitch(account.sub, { tool: "list_events" }, false);
    expect((await hint(graphRegistration!.clientState)).status).toBe(403);
  });

  it("registers only when enabled, rejects forged hints, wakes for a real hint, and recovers by polling", async () => {
    const email = "watch@example.test";
    const account = await seed(email, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
    fake.calendars[email] = [{ id: "main", summary: "Calendar", accessRole: "owner", timeZone: "UTC", events: [] }];
    const token = await bearer();
    const params = { name: "calendar.changed", arguments: { account: email, calendar_id: "main", start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" }, delivery: { mode: "webhook", url: "https://watch-events.test/hook", secret: `whsec_${btoa("0123456789abcdef0123456789abcdef")}` } };
    const sub = (await rpc(token, "events/subscribe", params, "/mcp/calendar")).body;
    expect(sub.result.id).toBeTruthy();
    await runDurableObjectAlarm(stub());
    expect(registration?.address).toBe("https://example.com/hooks/calendar/google");
    expect(registration?.token).toBeTruthy();
    expect(delivered).toHaveLength(0);

    const distant = Date.now() + 60 * 60_000;
    await runInDurableObject(stub(), (_instance, state) => state.storage.setAlarm(distant));
    expect((await postHint("wrong")).status).toBe(403);
    expect((await postHint(registration!.token, "wrong-resource")).status).toBe(403);
    expect(await runInDurableObject(stub(), (_instance, state) => state.storage.getAlarm())).toBe(distant);

    fake.calendars[email][0].events = [{ id: "one", summary: "private", start: { dateTime: "2026-12-15T01:00:00Z" }, end: { dateTime: "2026-12-15T02:00:00Z" } }];
    expect((await postHint(registration!.token)).status).toBe(202);
    const wake = await runInDurableObject(stub(), (_instance, state) => state.storage.getAlarm());
    expect(wake).not.toBeNull();
    expect(wake!).toBeLessThan(distant);
    await runDurableObjectAlarm(stub());
    expect(delivered).toHaveLength(1);
    expect(delivered[0].name).toBe("calendar.changed");
    expect(JSON.stringify(delivered)).not.toContain("private");

    fake.calendars[email][0].events[0].summary = "changed without a hint";
    await runDurableObjectAlarm(stub());
    expect(delivered).toHaveLength(2);
    await stub().setSwitch(account.sub, { tool: "list_events" }, false);
    expect((await postHint(registration!.token)).status).toBe(403);
    fake.calendars[email][0].events[0].summary = "after revocation";
    await runDurableObjectAlarm(stub());
    expect(delivered).toHaveLength(2);
  });

  it("keeps the inbound route disabled without explicit configuration", async () => {
    vars.CALENDAR_PUSH = "0";
    expect((await send("/hooks/calendar/google", { method: "POST" })).status).toBe(404);
    const email = "disabled@example.test";
    await seed(email, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
    fake.calendars[email] = [{ id: "main", summary: "Calendar", accessRole: "owner", timeZone: "UTC", events: [] }];
    const token = await bearer();
    const params = { name: "calendar.changed", arguments: { account: email, calendar_id: "main", start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" }, delivery: { mode: "webhook", url: "https://watch-events.test/hook", secret: `whsec_${btoa("0123456789abcdef0123456789abcdef")}` } };
    expect((await rpc(token, "events/subscribe", params, "/mcp/calendar")).body.result.id).toBeTruthy();
    await runDurableObjectAlarm(stub());
    expect(registration).toBeUndefined();
  });
});
