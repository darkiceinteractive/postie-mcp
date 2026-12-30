import { abortAllDurableObjects, reset } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { afterEach, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, installFake, type FakeCalendar, type FakeCalendarEvent } from "./fake-google";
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
      zoho: ["ZohoCalendar.calendar.READ", "ZohoCalendar.event.READ"],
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
    for (const a of [g, m]) {
      expect(a).toMatchObject({ status: "ok", services: { calendar: false } });
      await stub().setSwitch(a.sub, { group: "calendar_edit" }, true);
    }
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

  it("starts with calendar reads only even when the provider grants writes", async () => {
    expect(await seed(G, { scopes: G_CAL })).toMatchObject({ status: "ok", services: { calendar: true } });
    // Calendars.ReadWrite includes Calendars.Read, so a grant of only the write permission counts.
    expect(await seedMs(M, [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.readWrite])).toMatchObject({ status: "ok", services: { calendar: true } });
    const enabled = await stub().listEnabledTools();
    expect(enabled).toEqual(expect.arrayContaining(["list_calendars", "list_events", "get_event", "find_free_time"]));
    for (const tool of ["create_event", "update_event", "delete_event", "respond_event"]) expect(enabled).not.toContain(tool);
    for (const account of ["g", "m"]) {
      expect((await call("create_event", { account, title: "x", start: "2026-12-15", end: "2026-12-16" })).text).toMatch(/Calendar changes switch is off/);
    }
    expect(googleWrites()).toHaveLength(0);
    expect(graphWrites()).toHaveLength(0);
  });

  it("does not take Google's calendar.events for calendar.readonly, which Google needs for calendar lists and free/busy", async () => {
    await seed(G, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.events] });
    expect((await call("list_calendars", { account: "g" })).text).toMatch(/needs_scopes/);
  });

  it("keeps the owner's Calendar changes choice across restarts and re-linking", async () => {
    const g = await seed(G, { scopes: G_CAL });
    for (const on of [true, false]) {
      await stub().setSwitch(g.sub, { group: "calendar_edit" }, on);
      await abortAllDurableObjects();
      const linked = await seed(G, { scopes: G_CAL });
      expect(linked.groups).toMatchObject({ calendar: true, calendar_edit: on, invite: false });
      const enabled = await stub().listEnabledTools();
      for (const tool of ["create_event", "update_event", "delete_event"]) expect(enabled.includes(tool)).toBe(on);
    }
  });
});

describe("calendar tools on Google", () => {
  beforeEach(async () => {
    const g = await seed(G, { scopes: G_CAL });
    await stub().setSwitch(g.sub, { group: "calendar_edit" }, true);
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

  it("changes only the zone of a timed event, keeping its times", async () => {
    const r = await call("update_event", { account: "g", event_id: "solo", timezone: "Australia/Sydney" });
    expect(r.ok).toBe(true);
    expect(googleWrites().map((c) => c.body)).toEqual([
      { start: { dateTime: "2026-12-15T09:00:00+10:00", timeZone: "Australia/Sydney" }, end: { dateTime: "2026-12-15T10:00:00+10:00", timeZone: "Australia/Sydney" } },
    ]);
    expect(r.json.event).toMatchObject({ start: "2026-12-15T09:00:00+10:00", end: "2026-12-15T10:00:00+10:00", timezone: "Australia/Sydney", all_day: false });
  });

  it("creates an all-day event and lists it with dates", async () => {
    const made = await call("create_event", { account: "g", title: "Leave", start: "2026-12-18", end: "2026-12-19" });
    expect(made.ok).toBe(true);
    expect(googleWrites()[0].body).toEqual({ summary: "Leave", start: { date: "2026-12-18" }, end: { date: "2026-12-19" } });
    const listed = (await call("list_events", { account: "g", ...WEEK })).json.events.find((e: any) => e.id === made.json.event.id);
    expect(listed).toMatchObject({ title: "Leave", start: "2026-12-18", end: "2026-12-19", all_day: true, timezone: null });
  });

  it("does not count the account's own address as an attendee", async () => {
    expect((await call("create_event", { account: "g", title: "Me", start: "2026-12-18", end: "2026-12-19", attendees: [G.toUpperCase()] })).ok).toBe(true);
  });
});

describe("calendar tools on Microsoft", () => {
  beforeEach(async () => {
    const m = await seedMs(M, M_CAL);
    await stub().setSwitch(m.sub, { group: "calendar_edit" }, true);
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

  it("creates an event with an attendee once Invites is on, and sends Graph the invitation", async () => {
    const [acct] = await stub().listAccounts();
    await stub().setSwitch(acct.sub, { group: "invite" }, true);
    const made = await call("create_event", {
      account: "m",
      title: "Sync",
      start: "2026-12-18T09:00:00+10:00",
      end: "2026-12-18T10:00:00+10:00",
      timezone: "Australia/Brisbane",
      attendees: ["Guest Person <guest@example.test>"],
    });
    expect(made.ok).toBe(true);
    const posts = graphWrites();
    expect(posts.map((c) => [c.method, c.path])).toEqual([["POST", "events"]]);
    expect(posts[0].body).toEqual({
      subject: "Sync",
      isAllDay: false,
      start: { dateTime: "2026-12-18T09:00:00", timeZone: "Australia/Brisbane" },
      end: { dateTime: "2026-12-18T10:00:00", timeZone: "Australia/Brisbane" },
      attendees: [{ emailAddress: { address: "guest@example.test", name: "Guest Person" }, type: "required" }],
    });
    expect(made.json.event).toMatchObject({ title: "Sync", start: "2026-12-18T09:00:00+10:00", attendees: [{ email: "guest@example.test", name: "Guest Person", response: "needs_action" }] });
  });

  it("creates an all-day event and lists it with dates", async () => {
    const made = await call("create_event", { account: "m", title: "Leave", start: "2026-12-18", end: "2026-12-19" });
    expect(made.ok).toBe(true);
    expect(graphWrites()[0].body).toMatchObject({ isAllDay: true, start: { dateTime: "2026-12-18T00:00:00", timeZone: "UTC" }, end: { dateTime: "2026-12-19T00:00:00", timeZone: "UTC" } });
    const listed = (await call("list_events", { account: "m", ...WEEK })).json.events.find((e: any) => e.id === made.json.event.id);
    expect(listed).toMatchObject({ title: "Leave", start: "2026-12-18", end: "2026-12-19", all_day: true });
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

describe("calendar lists within the subrequest budget", () => {
  const vars = env as unknown as { SUBREQUEST_BUDGET?: string };
  beforeEach(() => {
    vars.SUBREQUEST_BUDGET = "30";
  });
  afterEach(() => {
    delete vars.SUBREQUEST_BUDGET;
  });

  // Every request the fakes saw: provider calls and token refreshes alike.
  const googleSpent = (email?: string) => fake.calls.filter((c) => (c.kind === "calendar" || c.kind === "token") && (!email || c.auth === email)).length;
  const graphSpent = (mailbox?: string) => msFake.calls.filter((c) => !mailbox || c.mailbox === mailbox).length;

  function manyGoogleCalendars(email: string, count: number) {
    fake.calendars[email] = Array.from({ length: count }, (_, i): FakeCalendar => ({
      id: i === 0 ? email : `c${i}@group.calendar.test`,
      summary: `Calendar ${i}`,
      primary: i === 0,
      accessRole: "reader",
      timeZone: "Australia/Brisbane",
      events: [gEvent(`${email}-e${i}`, "2026-12-15T09:00:00+10:00", "2026-12-15T10:00:00+10:00")],
    }));
  }

  function manyMsCalendars(mailbox: string, count: number) {
    msFake.calendars[mailbox] = Array.from({ length: count }, (_, i) => ({ id: `cal-${i}`, name: `Calendar ${i}`, isDefaultCalendar: i === 0, canEdit: true }));
    msFake.events[mailbox] = Array.from({ length: count }, (_, i) =>
      msEvent({ id: `${mailbox}-e${i}`, calendar: `cal-${i}`, subject: `Event ${i}`, start: "2026-12-15T09:00:00+10:00", end: "2026-12-15T10:00:00+10:00" }),
    );
  }

  it("reads a Google account's calendar list and calendars only as far as the budget allows, primary first, and says what it left out", async () => {
    await seed(G, { scopes: G_CAL });
    manyGoogleCalendars(G, 40);
    fake.calendarPageSize = 2;
    const r = await call("list_events", { account: "g", ...WEEK });
    expect(r.ok).toBe(true);
    expect(googleSpent()).toBeLessThanOrEqual(30);
    expect(r.json.events.map((e: any) => e.calendar)).toContain(G);
    // 10 list pages give 20 calendars; the 17 calls left read 17 of them.
    expect(r.json.events).toHaveLength(17);
    expect(r.json.truncated).toMatch(/^3 calendars were not read, and the account has more calendars than were listed/);
    const cals = await call("list_calendars", { account: "g" });
    expect(cals.json.calendars).toHaveLength(20);
    expect(cals.json.truncated).toMatch(/more calendars than were listed/);
  });

  it("never reports free time from an incomplete set of Outlook calendar pages", async () => {
    await seedMs(M, M_CAL);
    manyMsCalendars(M, 20);
    msFake.calendarPageSize = 1;
    msFake.events[M].push(...msFake.events[M].map((event) => ({ ...event, id: event.id + "-extra" })));
    const r = await call("find_free_time", { account: "m", ...WEEK, calendar_ids: msFake.calendars[M].map((c) => c.id), duration_minutes: 30 });
    expect(r.ok).toBe(false);
    expect(r.text).toMatch(/shorter range/i);
    expect(graphSpent()).toBeLessThanOrEqual(30);
    expect(msFake.calls.filter((c) => c.path.endsWith("calendarView")).length).toBe(27);
  });

  it("does not make an unbudgeted retry for a throttled Outlook calendar page", async () => {
    await seedMs(M, M_CAL);
    manyMsCalendars(M, 1);
    msFake.throttleOnce.add("calendars/cal-0/calendarView");
    const r = await call("find_free_time", { account: "m", ...WEEK, calendar_ids: ["cal-0"], duration_minutes: 30 });
    expect(r.ok).toBe(false);
    expect(msFake.calls.filter((c) => c.path.endsWith("calendarView"))).toHaveLength(1);
  });

  it("shares an Outlook account's calls between its calendars, main calendar first, and says what it left out", async () => {
    await seedMs(M, M_CAL);
    manyMsCalendars(M, 30);
    // 600 events on the main calendar that the query does not match: reading them all would take 3 pages.
    for (let i = 0; i < 600; i++) msFake.events[M].push(msEvent({ id: `filler-${i}`, calendar: "cal-0", subject: "Filler", start: "2026-12-16T09:00:00+10:00", end: "2026-12-16T10:00:00+10:00" }));
    const r = await call("list_events", { account: "m", ...WEEK, query: "event" });
    expect(r.ok).toBe(true);
    expect(graphSpent()).toBeLessThanOrEqual(30);
    // 27 calls: 1 for the calendar list, 26 for 25 calendars, so the main calendar gets 2 pages and is cut short.
    expect(r.json.events).toHaveLength(25);
    expect(msFake.calls.filter((c) => c.path === "calendars/cal-0/calendarView")).toHaveLength(2);
    expect(r.json.truncated).toMatch(/^5 calendars were not read, and 1 calendar was not read to the end/);
  });

  it('keeps account "all" across several accounts within the budget', async () => {
    const others = ["g2@example.test", "g3@example.test"];
    await seed(G, { scopes: G_CAL });
    for (const email of others) await seed(email, { scopes: G_CAL });
    await seedMs(M, M_CAL);
    for (const email of [G, ...others]) manyGoogleCalendars(email, 40);
    manyMsCalendars(M, 40);
    const r = await call("list_events", { account: "all", ...WEEK });
    expect(r.ok).toBe(true);
    expect(r.json.errors).toEqual([]);
    expect(googleSpent() + graphSpent()).toBeLessThanOrEqual(30);
    // 4 accounts share 30: 7 each, less a token refresh, leaves 6 calls: the list and 5 calendars.
    expect(r.json.results).toHaveLength(4);
    for (const result of r.json.results) {
      expect(result.events).toHaveLength(5);
      expect(result.truncated).toMatch(/^35 calendars were not read/);
    }
  });
});
