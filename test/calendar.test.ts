import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, installFake, type FakeCalendarEvent } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msEvent, msFake } from "./fake-microsoft";
import { seed, stub } from "./helpers";
import { ALL_SCOPES } from "./scopes";
import { CALENDAR_SCOPES, MS_CALENDAR_SCOPES } from "../src/calendar-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { SERVICES } from "../src/providers";

const BASE = "https://example.com";
const G = "g@example.test";
const M = "m@contoso.test";
const G_CAL = [...ALL_SCOPES, CALENDAR_SCOPES.read, CALENDAR_SCOPES.events];
const M_CAL = [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.read, MS_CALENDAR_SCOPES.readWrite];
const WEEK = { start: "2026-12-14T00:00:00+10:00", end: "2026-12-21T00:00:00+10:00" };

const call = async (name: string, args: Record<string, unknown>) => {
  const r = await stub().callTool(name, args, BASE);
  return { ok: r.ok, text: r.text, json: r.ok ? JSON.parse(r.text) : null };
};

async function seedMs(email: string, scopes: string[]) {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  return stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes, provider: "microsoft" });
}

const gEvent = (id: string, start: string, end: string, more: Partial<FakeCalendarEvent> = {}): FakeCalendarEvent => ({
  id,
  status: "confirmed",
  summary: `Event ${id}`,
  start: { dateTime: start, timeZone: "Australia/Brisbane" },
  end: { dateTime: end, timeZone: "Australia/Brisbane" },
  ...more,
});

function googleCalendars() {
  fake.calendars[G] = [
    {
      id: G,
      summary: "Main",
      primary: true,
      accessRole: "owner",
      timeZone: "Australia/Brisbane",
      events: [
        gEvent("solo", "2026-12-15T09:00:00+10:00", "2026-12-15T10:00:00+10:00", { description: "Bring notes" }),
        gEvent("meet", "2026-12-16T09:00:00+10:00", "2026-12-16T10:00:00+10:00", {
          organizer: { email: G, self: true },
          attendees: [
            { email: G, self: true, organizer: true, responseStatus: "accepted" },
            { email: "guest@example.test", responseStatus: "needsAction" },
          ],
        }),
        gEvent("invited", "2026-12-17T09:00:00+10:00", "2026-12-17T10:00:00+10:00", {
          organizer: { email: "boss@example.test" },
          attendees: [
            { email: "boss@example.test", organizer: true, responseStatus: "accepted" },
            { email: G, self: true, responseStatus: "needsAction" },
          ],
        }),
      ],
    },
    { id: "team@group.calendar.test", summary: "Team", accessRole: "reader", timeZone: "Australia/Brisbane", events: [gEvent("team1", "2026-12-14T13:00:00+10:00", "2026-12-14T14:00:00+10:00")] },
  ];
}

function microsoftEvents() {
  msFake.events[M] = [
    msEvent({ id: "solo", subject: "Solo", start: "2026-12-15T09:00:00+10:00", end: "2026-12-15T10:00:00+10:00", zone: "Australia/Brisbane", isOrganizer: true, organizer: M }),
    msEvent({ id: "meet", subject: "Meet", start: "2026-12-16T09:00:00+10:00", end: "2026-12-16T10:00:00+10:00", zone: "Australia/Brisbane", isOrganizer: true, organizer: M, attendees: [{ email: "guest@example.test" }] }),
    msEvent({ id: "invited", subject: "Invited", start: "2026-12-17T09:00:00+10:00", end: "2026-12-17T10:00:00+10:00", zone: "Australia/Brisbane", organizer: "boss@example.test", attendees: [{ email: M }] }),
  ];
}

const googleWrites = () => fake.calls.filter((c) => c.kind === "calendar" && c.method !== "GET");
const graphWrites = () => msFake.calls.filter((c) => c.kind === "graph" && c.method !== "GET" && /events/.test(c.path));

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  await reset();
  await abortAllDurableObjects();
});

describe("calendar service and scopes", () => {
  it("asks for the read and the write calendar scopes of each provider", () => {
    expect(SERVICES.calendar.scopes).toEqual({
      google: [CALENDAR_SCOPES.read, CALENDAR_SCOPES.events],
      microsoft: [MS_CALENDAR_SCOPES.read, MS_CALENDAR_SCOPES.readWrite],
    });
  });

  it("adds the calendar scopes to what an existing account holds", async () => {
    const g = await seed(G, { sub: "g-1" });
    expect((await stub().linkScopes(g.sub, "google", ["calendar"]))!.scopes).toEqual([...ALL_SCOPES, CALENDAR_SCOPES.read, CALENDAR_SCOPES.events]);
    const m = await seedMs(M, MS_BASE_SCOPES);
    expect((await stub().linkScopes(m.sub, "microsoft", ["calendar"]))!.scopes).toEqual([...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.read, MS_CALENDAR_SCOPES.readWrite]);
  });

  it("keeps an account without calendar scopes ok for mail and refuses calendar tools with needs_scopes", async () => {
    const g = await seed(G);
    const m = await seedMs(M, MS_BASE_SCOPES);
    for (const a of [g, m]) expect(a).toMatchObject({ status: "ok", services: { calendar: false } });
    expect(await stub().listEnabledTools()).not.toContain("list_events");
    for (const account of ["g", "m"]) {
      const refused = await call("list_events", { account, ...WEEK });
      expect(refused.ok).toBe(false);
      expect(refused.text).toMatch(/needs_scopes/);
      expect((await call("create_event", { account, title: "x", start: "2026-12-15", end: "2026-12-16" })).text).toMatch(/needs_scopes/);
    }
    expect((await call("search", { account: "g", query: "x" })).ok).toBe(true);
    expect(fake.calls.some((c) => c.kind === "calendar")).toBe(false);
    expect(msFake.calls.some((c) => /calendar|events/.test(c.path))).toBe(false);
  });

  it("shows the service as granted, and lists the calendar tools, once the scopes are held", async () => {
    expect(await seed(G, { scopes: G_CAL })).toMatchObject({ status: "ok", services: { calendar: true } });
    // Calendars.ReadWrite includes Calendars.Read, so a grant of only the write permission counts.
    expect(await seedMs(M, [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.readWrite])).toMatchObject({ status: "ok", services: { calendar: true } });
    expect(await stub().listEnabledTools()).toEqual(expect.arrayContaining(["list_calendars", "list_events", "get_event", "find_free_time", "create_event", "update_event", "delete_event"]));
    expect(await stub().listEnabledTools()).not.toContain("respond_event");
  });

  it("does not take Google's calendar.events for calendar.readonly, which Google needs for calendar lists and free/busy", async () => {
    await seed(G, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.events] });
    expect((await call("list_calendars", { account: "g" })).text).toMatch(/needs_scopes/);
  });

  it("refuses calendar changes when Calendar changes is switched off", async () => {
    const g = await seed(G, { scopes: G_CAL });
    await stub().setSwitch(g.sub, { group: "calendar_edit" }, false);
    expect((await call("create_event", { account: "g", title: "x", start: "2026-12-15", end: "2026-12-16" })).text).toMatch(/switched off/);
    expect(googleWrites()).toHaveLength(0);
  });
});

describe("calendar tools on Google", () => {
  beforeEach(async () => {
    await seed(G, { scopes: G_CAL });
    googleCalendars();
  });

  it("lists calendars and events across every calendar, soonest first, with untrusted descriptions", async () => {
    const cals = await call("list_calendars", { account: "g" });
    expect(cals.json.calendars.map((c: any) => [c.id, c.primary, c.can_edit])).toEqual([[G, true, true], ["team@group.calendar.test", false, false]]);
    const list = await call("list_events", { account: "g", ...WEEK });
    expect(list.ok).toBe(true);
    expect(list.json.events.map((e: any) => e.id)).toEqual(["team1", "solo", "meet", "invited"]);
    const solo = list.json.events.find((e: any) => e.id === "solo");
    expect(solo).toMatchObject({ calendar: G, start: "2026-12-15T09:00:00+10:00", timezone: "Australia/Brisbane", all_day: false });
    expect(solo.description).toContain("Bring notes");
    expect(solo.description).not.toBe("Bring notes");
  });

  it("gets an event and finds free time", async () => {
    expect((await call("get_event", { account: "g", event_id: "meet" })).json.event.attendees).toHaveLength(2);
    const free = await call("find_free_time", { account: "g", start: "2026-12-15T08:00:00+10:00", end: "2026-12-15T12:00:00+10:00", duration_minutes: 30 });
    expect(free.json.free).toEqual([
      { start: "2026-12-15T08:00:00+10:00", end: "2026-12-15T09:00:00+10:00" },
      { start: "2026-12-15T10:00:00+10:00", end: "2026-12-15T12:00:00+10:00" },
    ]);
  });

  it("creates, updates and deletes an event without attendees while Invites is off", async () => {
    const made = await call("create_event", { account: "g", title: "Focus", start: "2026-12-18T09:00:00+10:00", end: "2026-12-18T11:00:00+10:00" });
    expect(made.ok).toBe(true);
    const id = made.json.event.id;
    expect((await call("update_event", { account: "g", event_id: id, title: "Deep focus" })).json.event.title).toBe("Deep focus");
    expect((await call("delete_event", { account: "g", event_id: id })).json).toMatchObject({ account: "g", deleted: true });
    expect(fake.calendars[G][0].events.some((e) => e.id === id)).toBe(false);
  });

  it("refuses changes that involve attendees unless Invites is on", async () => {
    const withGuest = await call("create_event", { account: "g", title: "Sync", start: "2026-12-18T09:00:00+10:00", end: "2026-12-18T10:00:00+10:00", attendees: ["guest@example.test"] });
    expect(withGuest.ok).toBe(false);
    expect(withGuest.text).toMatch(/Invites switch/);
    // The stored event has a guest, so a change or a delete would notify them.
    expect((await call("update_event", { account: "g", event_id: "meet", title: "Renamed" })).text).toMatch(/Invites switch/);
    expect((await call("update_event", { account: "g", event_id: "meet", attendees: [] })).text).toMatch(/Invites switch/);
    expect((await call("delete_event", { account: "g", event_id: "meet" })).text).toMatch(/Invites switch/);
    // Adding a guest to an event that has none is an invitation too.
    expect((await call("update_event", { account: "g", event_id: "solo", attendees: ["guest@example.test"] })).text).toMatch(/Invites switch/);
    expect((await call("respond_event", { account: "g", event_id: "invited", response: "accept" })).text).toMatch(/switched off/);
    expect(googleWrites()).toHaveLength(0);
  });

  it("allows those changes once Invites is on", async () => {
    const [acct] = await stub().listAccounts();
    await stub().setSwitch(acct.sub, { group: "invite" }, true);
    expect((await call("create_event", { account: "g", title: "Sync", start: "2026-12-18T09:00:00+10:00", end: "2026-12-18T10:00:00+10:00", attendees: ["guest@example.test"] })).ok).toBe(true);
    expect((await call("update_event", { account: "g", event_id: "meet", title: "Renamed" })).ok).toBe(true);
    expect((await call("respond_event", { account: "g", event_id: "invited", response: "accept" })).ok).toBe(true);
    expect((await call("delete_event", { account: "g", event_id: "meet" })).ok).toBe(true);
    expect(googleWrites().every((c) => c.path.includes("sendUpdates=all"))).toBe(true);
  });

  it("does not count the account's own address as an attendee", async () => {
    expect((await call("create_event", { account: "g", title: "Me", start: "2026-12-18", end: "2026-12-19", attendees: [G.toUpperCase()] })).ok).toBe(true);
  });
});

describe("calendar tools on Microsoft", () => {
  beforeEach(async () => {
    await seedMs(M, M_CAL);
    microsoftEvents();
  });

  it("lists calendars and events, gets an event and finds free time", async () => {
    expect((await call("list_calendars", { account: "m" })).json.calendars).toEqual([expect.objectContaining({ id: "cal-main", primary: true })]);
    const list = await call("list_events", { account: "m", ...WEEK });
    expect(list.json.events.map((e: any) => e.id)).toEqual(["solo", "meet", "invited"]);
    expect((await call("get_event", { account: "m", event_id: "meet" })).json.event.attendees).toEqual([expect.objectContaining({ email: "guest@example.test" })]);
    const free = await call("find_free_time", { account: "m", start: "2026-12-15T08:00:00+10:00", end: "2026-12-15T12:00:00+10:00", duration_minutes: 30 });
    expect(free.json.free).toEqual([
      { start: "2026-12-15T08:00:00+10:00", end: "2026-12-15T09:00:00+10:00" },
      { start: "2026-12-15T10:00:00+10:00", end: "2026-12-15T12:00:00+10:00" },
    ]);
  });

  it("creates, updates and deletes an event without attendees while Invites is off", async () => {
    const made = await call("create_event", { account: "m", title: "Focus", start: "2026-12-18T09:00:00+10:00", end: "2026-12-18T11:00:00+10:00", timezone: "Australia/Brisbane" });
    expect(made.ok).toBe(true);
    const id = made.json.event.id;
    expect((await call("update_event", { account: "m", event_id: id, title: "Deep focus" })).json.event.title).toBe("Deep focus");
    expect((await call("delete_event", { account: "m", event_id: id })).ok).toBe(true);
    expect(msFake.events[M].some((e) => e.id === id)).toBe(false);
  });

  it("refuses changes that involve attendees unless Invites is on", async () => {
    expect((await call("create_event", { account: "m", title: "Sync", start: "2026-12-18", end: "2026-12-19", attendees: ["guest@example.test"] })).text).toMatch(/Invites switch/);
    expect((await call("update_event", { account: "m", event_id: "meet", location: "Room 2" })).text).toMatch(/Invites switch/);
    expect((await call("delete_event", { account: "m", event_id: "meet" })).text).toMatch(/Invites switch/);
    expect((await call("respond_event", { account: "m", event_id: "invited", response: "decline" })).text).toMatch(/switched off/);
    expect(graphWrites()).toHaveLength(0);

    const [acct] = await stub().listAccounts();
    await stub().setSwitch(acct.sub, { group: "invite" }, true);
    expect((await call("update_event", { account: "m", event_id: "meet", location: "Room 2" })).ok).toBe(true);
    expect((await call("respond_event", { account: "m", event_id: "invited", response: "decline" })).ok).toBe(true);
    expect((await call("delete_event", { account: "m", event_id: "meet" })).ok).toBe(true);
  });
});

describe("calendar tools across providers", () => {
  it('lists calendars and events for account "all", and names an account the gate refused', async () => {
    await seed(G, { scopes: G_CAL });
    await seedMs(M, M_CAL);
    await seed("mail-only@example.test");
    googleCalendars();
    microsoftEvents();
    const all = await call("list_events", { account: "all", ...WEEK });
    expect(all.ok).toBe(true);
    expect(all.json.results.map((r: any) => [r.account, r.events.length]).sort()).toEqual([["g", 4], ["m", 3]]);
    expect(all.json.errors).toEqual([{ account: "mail-only", error: expect.stringMatching(/needs_scopes/) }]);
    const cals = await call("list_calendars", { account: "all" });
    expect(cals.json.results.map((r: any) => r.account).sort()).toEqual(["g", "m"]);
  });
});
