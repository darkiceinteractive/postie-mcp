// Awkward calendar cases that once reached the wrong people, changed the wrong event or hid events. One test per fault.
import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, installFake, type FakeCalendarEvent } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msEvent, msFake, type FakeEvent } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { ALL_SCOPES } from "./scopes";
import { CALENDAR_SCOPES, MS_CALENDAR_SCOPES } from "../src/calendar-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { ZOHO_BASE_SCOPES } from "../src/zoho";

const BASE = "https://example.com";
const G = "g@example.test";
const M = "m@contoso.test";
const Z = "z@zoho.test";
const WEEK = { start: "2026-12-14T00:00:00+10:00", end: "2026-12-21T00:00:00+10:00" };
const HOUR = { start: "2026-12-18T09:00:00+10:00", end: "2026-12-18T10:00:00+10:00" };

const call = async (name: string, args: Record<string, unknown>) => {
  const r = await stub().callTool(name, args, BASE);
  return { ok: r.ok, text: r.text, json: r.ok ? JSON.parse(r.text) : null };
};

// Set by a test to answer a request before the fakes do.
let intercept: ((req: Request) => Response | undefined) | null = null;

beforeAll(() => {
  installFake();
  const inner = globalThis.fetch;
  globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => intercept?.(new Request(input, init)) ?? inner(input as RequestInfo, init);
});
beforeEach(async () => {
  intercept = null;
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
});

const gEvent = (id: string, start: string, end: string, more: Partial<FakeCalendarEvent> = {}): FakeCalendarEvent => ({
  id, status: "confirmed", summary: `Event ${id}`,
  start: { dateTime: start, timeZone: "Australia/Brisbane" }, end: { dateTime: end, timeZone: "Australia/Brisbane" }, ...more,
});

async function google(events: FakeCalendarEvent[], invites = false) {
  const a = await seed(G, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read, CALENDAR_SCOPES.events] });
  fake.calendars[G] = [{ id: G, summary: "Main", primary: true, accessRole: "owner", timeZone: "Australia/Brisbane", events }];
  await stub().setSwitch(a.sub, { group: "calendar_edit" }, true);
  if (invites) await stub().setSwitch(a.sub, { group: "invite" }, true);
}

async function microsoft(events: FakeEvent[] = [], invites = false) {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  const a = await stub().upsertAccount({ sub: `ms:id-${M}`, email: M, refreshToken: `msrt-${M}`, scopes: [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.read, MS_CALENDAR_SCOPES.readWrite], provider: "microsoft" });
  msFake.events[M] = events;
  await stub().setSwitch(a.sub, { group: "calendar_edit" }, true);
  if (invites) await stub().setSwitch(a.sub, { group: "invite" }, true);
}

async function zoho(events: any[], invites = false) {
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  zohoFake.codes["zc"] = { zuid: 8800001, email: Z, scope: [...ZOHO_BASE_SCOPES, "ZohoCalendar.calendar.READ", "ZohoCalendar.event.ALL", "ZohoCalendar.freebusy.READ"].join(" ") };
  const r = await stub().linkZoho("zc", `${BASE}/zoho/callback`, ZOHO_BASE_SCOPES, "au");
  if ("error" in r) throw new Error(r.error);
  zohoFake.calendarEvents[Z] = events;
  await stub().setSwitch(r.account.sub, { group: "calendar_edit" }, true);
  if (invites) await stub().setSwitch(r.account.sub, { group: "invite" }, true);
}
const zEvent = (uid: string, start: string, end: string, more: object = {}) => ({ uid, etag: "1", title: uid, isallday: false, dateandtime: { start, end, timezone: "Australia/Brisbane" }, ...more });

const own = { isOrganizer: true, organizer: M };
const msWrites = () => msFake.calls.filter((c) => c.kind === "graph" && c.method !== "GET" && /events/.test(c.path)) as any[];
const msStored = (id: string) => msFake.events[M].find((e) => e.id === id)!;
const googleWrites = () => fake.calls.filter((c) => c.kind === "calendar" && c.method !== "GET") as any[];

describe("who a change reaches", () => {
  const crafted = (self: string) => [`${self} ( <guest@evil.test>`, `${self}" <guest@evil.test>`, `"guest@evil.test" <${self}>`];

  it.each(["g", "m", "z"])("refuses attendee text that reads as two addresses, before any request (%s)", async (account) => {
    if (account === "g") await google([gEvent("solo", HOUR.start, HOUR.end)], true);
    if (account === "m") await microsoft([msEvent({ id: "solo", subject: "Solo", ...HOUR, ...own })], true);
    if (account === "z") await zoho([zEvent("solo", "20261218T090000+1000", "20261218T100000+1000")], true);
    const before = zohoFake.serviceCalls.length;
    for (const text of crafted({ g: G, m: M, z: Z }[account]!)) {
      expect((await call("create_event", { account, title: "Sync", ...HOUR, attendees: [text] })).text).toMatch(/Not a clear attendee address/);
      expect((await call("update_event", { account, event_id: "solo", attendees: [text] })).text).toMatch(/Not a clear attendee address/);
    }
    expect([fake.calls.filter((c) => c.kind === "calendar").length, msFake.calls.length, zohoFake.serviceCalls.length - before]).toEqual([0, 0, 0]);
  });

  it("still takes a name with brackets, a quoted comma or the address itself before the address", async () => {
    await microsoft([], true);
    expect((await call("create_event", { account: "m", title: "Sync", ...HOUR, attendees: ['Jo (Sales) <jo@example.test>', '"Lee, Sam" <sam@example.test>', '"Kim@example.test" <kim@example.test>'] })).ok).toBe(true);
    expect(msWrites()[0].body.attendees.map((x: any) => x.emailAddress.address)).toEqual(["jo@example.test", "sam@example.test", "kim@example.test"]);
  });

  it("Google: an event someone else organises needs Invites even when only the account's own entry shows", async () => {
    await google([
      gEvent("theirs", HOUR.start, HOUR.end, { organizer: { email: "boss@example.test" }, attendees: [{ email: G, self: true, responseStatus: "needsAction" }] }),
      gEvent("omitted", HOUR.start, HOUR.end, { organizer: { email: G, self: true }, attendees: [{ email: G, self: true }], attendeesOmitted: true }),
    ]);
    for (const event_id of ["theirs", "omitted"]) {
      expect((await call("delete_event", { account: "g", event_id })).text).toMatch(/needs the Invites switch/);
      expect((await call("update_event", { account: "g", event_id, title: "x" })).text).toMatch(/needs the Invites switch/);
    }
    expect(googleWrites()).toHaveLength(0);
  });

  it("counts a guest or an organiser with no address as someone else", async () => {
    const nameless = { displayName: "Meeting room" } as any;
    await google([
      gEvent("guest", HOUR.start, HOUR.end, { organizer: { email: G, self: true }, attendees: [{ email: G, self: true }, nameless] }),
      gEvent("organiser", HOUR.start, HOUR.end, { organizer: nameless }),
      gEvent("mine", HOUR.start, HOUR.end, { attendees: [{ self: true } as any] }),
    ]);
    const guest = msEvent({ id: "guest", subject: "Guest", ...HOUR, ...own, attendees: [{ email: M }] });
    guest.attendees.push({ type: "required", emailAddress: { name: "Meeting room" } });
    const organiser = Object.assign(msEvent({ id: "organiser", subject: "Organiser", ...HOUR }), { organizer: { emailAddress: { name: "Boss" } } });
    await microsoft([guest, organiser]);
    for (const account of ["g", "m"]) for (const event_id of ["guest", "organiser"]) {
      expect((await call("delete_event", { account, event_id })).text, `${account} ${event_id}`).toMatch(/needs the Invites switch/);
    }
    expect([...googleWrites(), ...msWrites()]).toHaveLength(0);
    expect((await call("delete_event", { account: "g", event_id: "mine" })).ok).toBe(true);
  });

  it("Google: an owner's event on a secondary calendar, organised by the calendar itself, does not need Invites", async () => {
    await google([]);
    const team = "team@group.calendar.test";
    fake.calendars[G].push({ id: team, summary: "Team", accessRole: "owner", timeZone: "Australia/Brisbane", events: [gEvent("mine", HOUR.start, HOUR.end, { organizer: { email: team, self: true } })] });
    expect((await call("delete_event", { account: "g", calendar_id: team, event_id: "mine" })).ok).toBe(true);
  });

  it("Microsoft: an event someone else organises, or with a hidden guest list, needs Invites", async () => {
    await microsoft([
      msEvent({ id: "theirs", subject: "Theirs", ...HOUR, organizer: "boss@example.test", attendees: [{ email: M }] }),
      Object.assign(msEvent({ id: "hidden", subject: "Hidden", ...HOUR, ...own }), { hideAttendees: true }),
      // Outlook.com can name the owner by an address other than the one signed in with.
      msEvent({ id: "mine", subject: "Mine", ...HOUR, isOrganizer: true, organizer: "outlook_ABC@outlook.test" }),
    ]);
    for (const event_id of ["theirs", "hidden"]) expect((await call("delete_event", { account: "m", event_id })).text).toMatch(/needs the Invites switch/);
    expect(msWrites()).toHaveLength(0);
    expect((await call("delete_event", { account: "m", event_id: "mine" })).ok).toBe(true);
  });
});

describe("Zoho repeating events", () => {
  const series = (more: (day: string) => object) => ["01", "08", "15"].map((d) => zEvent("standup", `202612${d}T100000+1000`, `202612${d}T103000+1000`, more(`202612${d}T000000Z`)));

  it.each([
    ["occurrences", (slot: string) => ({ recurrenceid: slot })],
    ["a rule", () => ({ rrule: "FREQ=WEEKLY;COUNT=3" })],
    ["a repeat field", () => ({ repeat: { freq: "weekly", interval: 1 } })],
  ])("never changes, deletes or answers the series through one of its events, known by %s", async (_how, more) => {
    await zoho(series(more), true);
    const listed = (await call("list_events", { account: "z", calendar_id: "main", start: "2026-12-07T00:00:00+10:00", end: "2026-12-10T00:00:00+10:00" })).json.events;
    expect(listed).toHaveLength(1);
    const target = { account: "z", calendar_id: "main", event_id: listed[0].id };
    const before = structuredClone(zohoFake.calendarEvents[Z]);
    for (const [name, extra] of [["update_event", { title: "This week only" }], ["delete_event", {}], ["respond_event", { response: "decline" }]] as const) {
      const r = await call(name, { ...target, ...extra });
      expect(r.ok).toBe(false);
      expect(r.text).toMatch(/This event repeats.*Use Zoho Calendar/);
    }
    expect(zohoFake.calendarEvents[Z]).toEqual(before);
  });
});

describe("changing one thing keeps the rest", () => {
  it("Microsoft: refuses a new description on an online meeting and still changes its other fields", async () => {
    const body = "Agenda\nJoin: https://meet.example.test/x";
    await microsoft([Object.assign(msEvent({ id: "teams", subject: "Review", ...HOUR, ...own, body }), { isOnlineMeeting: true })]);
    const r = await call("update_event", { account: "m", event_id: "teams", title: "New", description: "Agenda: budget" });
    expect(r.text).toMatch(/online meeting.*nothing was changed/);
    expect(msWrites()).toHaveLength(0);
    expect((await call("update_event", { account: "m", event_id: "teams", title: "New", location: "Room 2" })).ok).toBe(true);
    expect(msStored("teams")).toMatchObject({ subject: "New", body: { content: body } });
  });

  it("Microsoft: adding a guest keeps optional guests optional and rooms as rooms", async () => {
    const ev = msEvent({ id: "meet", subject: "Meet", ...HOUR, ...own, attendees: [{ email: "opt@example.test" }, { email: "room@contoso.test" }, { email: "gone@example.test" }] });
    ev.attendees[0].type = "optional";
    ev.attendees[1].type = "resource";
    await microsoft([ev], true);
    expect((await call("update_event", { account: "m", event_id: "meet", attendees: ["OPT@example.test", "room@contoso.test", "new@example.test"] })).ok).toBe(true);
    expect(msStored("meet").attendees.map((a: any) => [a.emailAddress.address, a.type])).toEqual([["opt@example.test", "optional"], ["room@contoso.test", "resource"], ["new@example.test", "required"]]);
  });

  it("Google: adding a guest keeps the answers already given", async () => {
    await google([gEvent("meet", HOUR.start, HOUR.end, { attendees: [{ email: G, self: true, responseStatus: "accepted" }, { email: "a@example.test", responseStatus: "declined", comment: "away" }, { email: "gone@example.test" }] })], true);
    const r = await call("update_event", { account: "g", event_id: "meet", attendees: [G, "A@example.test", "b@example.test"] });
    expect(r.json.event.attendees.map((a: any) => [a.email, a.response])).toEqual([[G, "accepted"], ["a@example.test", "declined"], ["b@example.test", "needs_action"]]);
    expect(fake.calendars[G][0].events[0].attendees![1].comment).toBe("away");
  });

  it.each(["Australia/Sydney", "AUS Eastern Standard Time"])("Microsoft: moving an event kept in %s without naming a zone leaves it there", async (zone) => {
    await microsoft([msEvent({ id: "ev", subject: "Weekly", type: "seriesMaster", zone, start: "2026-12-15T09:00:00+11:00", end: "2026-12-15T10:00:00+11:00", ...own })]);
    expect((await call("update_event", { account: "m", event_id: "ev", start: "2026-12-15T10:00:00+11:00", end: "2026-12-15T11:00:00+11:00" })).ok).toBe(true);
    expect(msWrites()[0].body.start).toEqual({ dateTime: "2026-12-15T10:00:00", timeZone: zone });
  });

  it("Zoho: moving an event without naming a zone sends its own zone back", async () => {
    await zoho([zEvent("ev", "20261215T090000+1000", "20261215T100000+1000")], true);
    await call("update_event", { account: "z", calendar_id: "main", event_id: "ev", ...HOUR });
    expect(zohoFake.calendarEvents[Z][0].dateandtime).toEqual({ start: "20261217T230000Z", end: "20261218T000000Z", timezone: "Australia/Brisbane" });
  });
});

describe("Microsoft writes", () => {
  it("report success when only the read back failed", async () => {
    await microsoft([msEvent({ id: "solo", subject: "Solo", ...HOUR, ...own })], true);
    intercept = (req) => (req.method === "GET" && /\/me\/events\//.test(new URL(req.url).pathname) ? Response.json({ error: { message: "Service unavailable" } }, { status: 503 }) : undefined);
    const made = await call("create_event", { account: "m", title: "Sync", ...HOUR, description: "Agenda", attendees: ["guest@example.test"] });
    expect(made.json.event).toMatchObject({ title: "Sync", start: "2026-12-17T23:00:00Z", attendees: [{ email: "guest@example.test" }] });
    expect((await call("update_event", { account: "m", event_id: "solo", title: "Renamed" })).json.event).toMatchObject({ id: "solo", title: "Renamed" });
    expect(msWrites().map((c) => c.method)).toEqual(["POST", "PATCH"]);
  });

  // Sydney reads 02:30 twice on 4 April 2027, New York 01:30 twice on 7 November 2027.
  it.each([
    ["Australia/Sydney", "2027-04-04T02:30:00+11:00", "2027-04-04T02:30:00+10:00"],
    ["America/New_York", "2027-11-07T01:30:00-04:00", "2027-11-07T01:30:00-05:00"],
  ])("send both times of the repeated hour in %s without losing which one was meant", async (timezone, start, end) => {
    await microsoft();
    expect((await call("create_event", { account: "m", title: "Night shift", start, end, timezone })).ok).toBe(true);
    const utc = (s: string) => ({ dateTime: new Date(s).toISOString().slice(0, 19), timeZone: "UTC" });
    expect(msWrites()[0].body).toMatchObject({ start: utc(start), end: utc(end) });
  });
});

describe("events a list must not lose", () => {
  it("Google: follows a short page to the next one, and says so when it runs out of pages", async () => {
    await google([gEvent("old", "2026-12-01T09:00:00+10:00", "2026-12-01T10:00:00+10:00"), gEvent("dentist", "2026-12-15T09:00:00+10:00", "2026-12-15T10:00:00+10:00")]);
    fake.eventScanSize = 1;
    const r = await call("list_events", { account: "g", calendar_id: G, ...WEEK });
    expect(r.json).toMatchObject({ events: [{ id: "dentist" }], more: false });
    expect(r.json.truncated).toBeUndefined();
    fake.calendars[G][0].events.unshift(...Array.from({ length: 9 }, (_, i) => gEvent(`old${i}`, "2026-12-01T09:00:00+10:00", "2026-12-01T10:00:00+10:00")));
    expect((await call("list_events", { account: "g", calendar_id: G, ...WEEK })).json.truncated).toBe("1 calendar was not read to the end, to stay within request limits. Use a shorter range to read the rest.");
  });

  it("puts an all-day event before a morning event of the same day", async () => {
    await google([
      gEvent("nine", "2026-12-15T09:00:00+10:00", "2026-12-15T09:30:00+10:00"),
      { id: "allday", status: "confirmed", summary: "Leave", start: { date: "2026-12-15" }, end: { date: "2026-12-16" } },
    ]);
    expect((await call("list_events", { account: "g", ...WEEK, max_results: 1 })).json.events.map((e: any) => e.id)).toEqual(["allday"]);
  });

  it("Zoho: keeps zero-length events and leaves an unreadable one out with a note", async () => {
    await zoho([
      zEvent("real", "20261215T090000+1000", "20261215T100000+1000"),
      zEvent("reminder", "20261214T000000+1000", "20261214T000000+1000"),
      zEvent("day", "20261216", "20261216", { isallday: true }),
      zEvent("backwards", "20261217T100000+1000", "20261217T090000+1000"),
    ]);
    const r = await call("list_events", { account: "z", ...WEEK });
    expect(r.json.events.map((e: any) => [e.id, e.end])).toEqual([["reminder", "2026-12-14T00:00:00+10:00"], ["real", "2026-12-15T10:00:00+10:00"], ["day", "2026-12-17"]]);
    expect(r.json.truncated).toMatch(/^1 event was left out/);
  });

  it("Google: leaves an event with no usable times out with a note and keeps the rest soonest first", async () => {
    await google([]);
    const items = [gEvent("noon", "2026-12-15T12:00:00+10:00", "2026-12-15T13:00:00+10:00"), { id: "bad", status: "confirmed" }, gEvent("nine", "2026-12-15T09:00:00+10:00", "2026-12-15T10:00:00+10:00")];
    intercept = (req) => (req.method === "GET" && new URL(req.url).pathname.endsWith("/events") ? Response.json({ timeZone: "Australia/Brisbane", items }) : undefined);
    const r = await call("list_events", { account: "g", ...WEEK });
    expect(r.json.events.map((e: any) => e.id)).toEqual(["nine", "noon"]);
    expect(r.json.truncated).toMatch(/^1 event was left out/);
  });

  it("Microsoft: leaves events with no usable times out with a note, and they do not use up max_results", async () => {
    const at = (day: string) => ({ start: `2026-12-${day}T09:00:00+10:00`, end: `2026-12-${day}T10:00:00+10:00` });
    const custom = msEvent({ id: "custom", subject: "Custom zone", ...at("14") });
    custom.start.timeZone = "tzone://Microsoft/Custom";
    await microsoft([custom, msEvent({ id: "one", subject: "One", ...at("15") }), msEvent({ id: "two", subject: "Two", ...at("16") })]);
    const r = await call("list_events", { account: "m", ...WEEK, max_results: 1 });
    expect(r.json).toMatchObject({ events: [{ id: "one" }], more: true });
    expect(r.json.truncated).toMatch(/^1 event was left out/);

    intercept = (req) => (new URL(req.url).pathname.endsWith("/calendarView") ? Response.json({ value: [{ id: "bare", subject: "Bare" }] }) : undefined);
    expect((await call("list_events", { account: "m", ...WEEK })).json).toMatchObject({ events: [], truncated: expect.stringMatching(/^1 event was left out/) });
  });

  it("Zoho: a zero-length busy time does not stop find_free_time", async () => {
    await zoho([]);
    intercept = (req) => (new URL(req.url).pathname.endsWith("/calendars/freebusy") ? Response.json({ freebusy: [{ startTime: "20261215T000000Z", endTime: "20261215T000000Z", fbtype: "busy" }] }) : undefined);
    const r = await call("find_free_time", { account: "z", start: "2026-12-14T23:00:00Z", end: "2026-12-15T01:00:00Z", duration_minutes: 60 });
    expect(r.json.free).toHaveLength(1);
  });

  it("calendar.changed works when its window holds a zero-length event", async () => {
    await microsoft([msEvent({ id: "zero", subject: "Ping", start: "2026-12-15T09:00:00+10:00", end: "2026-12-15T09:00:00+10:00" })]);
    const out: any = await stub().pollEvents({ name: "calendar.changed", arguments: { account: "m", calendar_id: "cal-main", start: WEEK.start, end: "2026-12-20T00:00:00+10:00" } });
    expect(out.error).toBeUndefined();
  });
});
