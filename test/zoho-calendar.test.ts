import { describe, expect, it, vi } from "vitest";
import { zohoCalendar } from "../src/zoho-calendar";
import { CALENDAR_TOOLS, ZOHO_CALENDAR_SCOPES } from "../src/calendar-tools";
import { hasZohoScope } from "../src/zoho";
import type { ToolCtx } from "../src/tools";

const entry = { uid: "event@example.test", title: "Meeting", isallday: false, dateandtime: { start: "20261212T090000+1000", end: "20261212T100000+1000", timezone: "Australia/Brisbane" }, description: "Agenda", attendees: [{ email: "person@example.test", status: "ACCEPTED" }] };
const args = { account: "test", start: "2026-12-01T00:00:00Z", end: "2027-02-02T00:00:00Z", max_results: 50 };

function setup(respond: (path: string, query?: Record<string, unknown>) => unknown, callBudget = 10) {
  const request = vi.fn(async (_service: string, _method: string, path: string, options?: { query?: Record<string, unknown> }) => respond(path, options?.query));
  return { request, ctx: { zoho: { request }, callBudget, alias: "test", email: "user@example.test", provider: "zoho" } as unknown as ToolCtx };
}

describe("Zoho Calendar", () => {
  it("reports edit access only for known writable roles", async () => {
    const { ctx } = setup(() => ({ calendars: [{ uid: "a", privilege: "owner" }, { uid: "b", privilege: "read" }] }));
    const { calendars } = await zohoCalendar.listCalendars(ctx, { account: "test" });
    expect(calendars.map(c => c.can_edit)).toEqual([true, false]);
  });
  it("discovers all calendars and returns time-bounded recurring instances without duplicates at window boundaries", async () => {
    const { ctx, request } = setup((path) => path === "/calendars"
      ? { calendars: [{ uid: "main", name: "Main", isdefault: true }, { uid: "shared", name: "Shared" }] }
      : { events: [entry] });
    const result = await zohoCalendar.listEvents(ctx, args);
    expect(result.events).toHaveLength(2);
    expect(result.events[0]).toMatchObject({ id: entry.uid, start: "2026-12-12T09:00:00+10:00", timezone: "Australia/Brisbane", attendees: [{ response: "accepted" }] });
    expect(request).toHaveBeenCalledTimes(7);
    expect(request.mock.calls[0][3]?.query).toMatchObject({ category: "all", showhiddencal: true });
    for (const call of request.mock.calls.slice(1)) {
      expect(call[3]?.query?.byinstance).toBe(true);
      const range = JSON.parse(String(call[3]?.query?.range));
      expect(range.start).toMatch(/^\d{8}T\d{6}Z$/);
    }
  });

  it("reads the no-events entry as an empty range", async () => {
    const { ctx } = setup(() => ({ events: [{ message: "No events found." }] }));
    const result = await zohoCalendar.listEvents(ctx, { ...args, calendar_id: "main" });
    expect(result.events).toEqual([]);
    expect(result.skipped).toBeUndefined();
  });

  it("reports a partial calendar when the request budget runs out", async () => {
    const { ctx } = setup(() => ({ events: [] }), 1);
    const result = await zohoCalendar.listEvents(ctx, { ...args, calendar_id: "main" });
    expect(result.skipped).toEqual({ calendars: 0, cut_short: 1 });
  });

  it("uses the primary calendar for a single event and rejects malformed provider data", async () => {
    const { ctx, request } = setup((path) => path === "/calendars" ? { calendars: [{ uid: "main", isdefault: true }] } : { events: [entry] });
    expect((await zohoCalendar.getEvent(ctx, { account: "test", event_id: entry.uid })).id).toBe(entry.uid);
    expect(request.mock.calls[1][2]).toContain("event%40example.test");
    await expect(zohoCalendar.getEvent(ctx, { account: "test", calendar_id: "main", event_id: "different" })).rejects.toThrow("different event");
    const bad = setup(() => ({ events: [{ uid: "x" }] }));
    await expect(zohoCalendar.getEvent(bad.ctx, { account: "test", calendar_id: "main", event_id: "x" })).rejects.toThrow("invalid event");
    const error = setup(() => ({ error: "refused" }));
    await expect(zohoCalendar.listEvents(error.ctx, { ...args, calendar_id: "main" })).rejects.toThrow("invalid response");
  });

  it("exposes creation separately from read grants", () => {
    const rows = Object.fromEntries(CALENDAR_TOOLS.map((row) => [row.name, row]));
    expect(rows.list_calendars.zohoScope).toBe(ZOHO_CALENDAR_SCOPES.calendar);
    expect(rows.list_events.zohoScope).toBe(ZOHO_CALENDAR_SCOPES.events);
    expect(rows.get_event.zoho).toBeTypeOf("function");
    expect(rows.find_free_time.zohoScope).toBe(ZOHO_CALENDAR_SCOPES.freebusy);
    expect(rows.create_event.zoho).toBeTypeOf("function");
    expect(rows.create_event.zohoScope).toBe(ZOHO_CALENDAR_SCOPES.create);
    expect(rows.create_event.requiredScopes?.("zoho", { account: "test" })).toEqual([ZOHO_CALENDAR_SCOPES.calendar]);
    expect(hasZohoScope([ZOHO_CALENDAR_SCOPES.calendar], ZOHO_CALENDAR_SCOPES.events)).toBe(false);
    expect(hasZohoScope(["ZohoCalendar.event.ALL"], ZOHO_CALENDAR_SCOPES.events)).toBe(true);
    expect(rows.list_events.requiredScopes?.("zoho", { account: "test" })).toEqual([ZOHO_CALENDAR_SCOPES.calendar]);
    expect(rows.get_event.requiredScopes?.("zoho", { calendar_id: "main" })).toEqual([]);
  });

  it("returns free intervals across all Zoho calendars and refuses a calendar filter", async () => {
    const { ctx, request } = setup(() => ({ freebusy: [{ startTime: "20261212T090000Z", endTime: "20261212T100000Z", fbtype: "busy" }] }));
    const input = { account: "test", start: "2026-12-12T08:00:00Z", end: "2026-12-12T11:00:00Z", duration_minutes: 30 };
    expect(await zohoCalendar.findFreeTime(ctx, input)).toEqual([{ start: "2026-12-12T08:00:00.000Z", end: "2026-12-12T09:00:00.000Z" }, { start: "2026-12-12T10:00:00.000Z", end: "2026-12-12T11:00:00.000Z" }]);
    expect(request.mock.calls[0][3]?.query).toMatchObject({ sdate: "20261210T080000", edate: "20261214T110000", ftype: "eventbased" });
    await expect(zohoCalendar.findFreeTime(ctx, { ...input, calendar_ids: ["main"] })).rejects.toThrow("cannot filter");
  });

  it("creates events with converted instants and attendees, without retrying the write", async () => {
    const { ctx, request } = setup((path) => path === "/calendars" ? { calendars: [{ uid: "main", isdefault: true }] } : { events: [entry] });
    const created = await zohoCalendar.createEvent(ctx, { account: "test", title: "Meeting", start: "2026-12-12T09:00:00+10:00", end: "2026-12-12T10:00:00+10:00", attendees: ["person@example.test"] });
    expect(created.id).toBe(entry.uid);
    expect(request.mock.calls[1][1]).toBe("POST");
    expect(request.mock.calls[1][3]).toMatchObject({ once: true });
    const data = JSON.parse(String(request.mock.calls[1][3]?.query?.eventdata));
    expect(data).toMatchObject({ title: "Meeting", dateandtime: { start: "20261211T230000Z", end: "20261212T000000Z" }, attendees: [{ email: "person@example.test" }] });
  });

  it("patches only supplied fields and requires Invites even without named guests", async () => {
    const { ctx, request } = setup(() => ({ events: [entry] }));
    await zohoCalendar.updateEvent(ctx, { account: "test", calendar_id: "main", event_id: entry.uid, title: "Changed" });
    expect(request.mock.calls.map((c) => c[1])).toEqual(["GET", "PATCH"]);
    expect(JSON.parse(String(request.mock.calls[1][3]?.query?.eventdata))).toEqual({ title: "Changed" });
    const row = CALENDAR_TOOLS.find((item) => item.name === "update_event")!;
    expect(await row.withAttendees!(ctx, { account: "test", calendar_id: "main", event_id: entry.uid, title: "Changed" })).toBe(true);
    await expect(zohoCalendar.updateEvent(ctx, { account: "test", calendar_id: "main", event_id: entry.uid, attendees: [] })).rejects.toThrow("replace attendees");
  });

  it("reads the current event version and confirms deletion", async () => {
    const request = vi.fn().mockResolvedValueOnce({ events: [{ ...entry, etag: "123" }] }).mockResolvedValueOnce({ events: [{ uid: entry.uid, estatus: "deleted" }] });
    const ctx = { zoho: { request }, alias: "test", email: "user@example.test", provider: "zoho" } as unknown as ToolCtx;
    await zohoCalendar.deleteEvent(ctx, { account: "test", calendar_id: "main", event_id: entry.uid });
    expect(request.mock.calls[1][1]).toBe("DELETE");
    expect(JSON.parse(String(request.mock.calls[1][3].query.eventdata))).toEqual({ uid: entry.uid, etag: "123" });
    expect(request.mock.calls[1][3].once).toBe(true);
    const row = CALENDAR_TOOLS.find((item) => item.name === "delete_event")!;
    expect(await row.withAttendees!(ctx, { account: "test", event_id: entry.uid, calendar_id: "main" })).toBe(true);
  });

  it("sends and confirms each invitation response once", async () => {
    const request = vi.fn(async (_service: string, method: string, path: string) => method === "GET" ? { events: [entry] } : ({ uid: entry.uid, status: "success", attendees: [{ email: "user@example.test", status: path.endsWith("/accept") ? "ACCEPTED" : path.endsWith("/decline") ? "DECLINED" : "TENTATIVE" }] }));
    const ctx = { zoho: { request }, alias: "test", email: "user@example.test", provider: "zoho" } as unknown as ToolCtx;
    for (const [response, endpoint] of [["accept", "accept"], ["decline", "decline"], ["tentative", "tentativelyAccept"]] as const) {
      await zohoCalendar.respondEvent(ctx, { account: "test", calendar_id: "main", event_id: entry.uid, response });
      expect(request).toHaveBeenLastCalledWith("calendar-v2", "POST", `/calendars/main/events/event%40example.test/${endpoint}`, { once: true });
    }
    await expect(zohoCalendar.respondEvent(ctx, { account: "test", calendar_id: "main", event_id: entry.uid, response: "accept", comment: "Note" })).rejects.toThrow("does not support a note");
    const bad = setup((path) => path.endsWith("/event%40example.test") ? { events: [entry] } : ({ uid: entry.uid, status: "success", attendees: [{ email: "other@example.test", status: "ACCEPTED" }, { email: "user@example.test", status: "DECLINED" }] }));
    await expect(zohoCalendar.respondEvent(bad.ctx, { account: "test", calendar_id: "main", event_id: entry.uid, response: "accept" })).rejects.toThrow("Check the event");
    const row = CALENDAR_TOOLS.find((item) => item.name === "respond_event")!;
    expect(row.group).toBe("invite");
    expect(row.zohoScope).toBe(ZOHO_CALENDAR_SCOPES.update);
    expect(row.requiredScopes?.("zoho", { calendar_id: "main" })).toEqual([ZOHO_CALENDAR_SCOPES.events]);
    expect(row.requiredScopes?.("zoho", {})).toEqual([ZOHO_CALENDAR_SCOPES.events, ZOHO_CALENDAR_SCOPES.calendar]);
  });

  it("checks all-day boundaries in the event or calendar zone, including DST", async () => {
    const day = (start: string, end: string, timezone?: string) => ({ ...entry, isallday: true, dateandtime: { start, end, ...(timezone ? { timezone } : {}) } });
    const brisbane = setup((path) => path === "/calendars" ? { calendars: [{ uid: "main", timezone: "Australia/Brisbane" }] } : { events: [day("20261213", "20261214")] });
    const list = (ctx: ToolCtx, start: string, end: string) => zohoCalendar.listEvents(ctx, { account: "test", start, end, max_results: 50 });
    expect((await list(brisbane.ctx, "2026-12-13T00:00:00+10:00", "2026-12-13T09:00:00+10:00")).events).toHaveLength(1);
    expect((await list(brisbane.ctx, "2026-12-12T23:00:00+10:00", "2026-12-13T00:00:00+10:00")).events).toHaveLength(0);
    expect((await list(brisbane.ctx, "2026-12-14T00:00:00+10:00", "2026-12-14T01:00:00+10:00")).events).toHaveLength(0);
    const dst = setup((path) => path === "/calendars" ? { calendars: [{ uid: "main" }] } : { events: [day("20260308", "20260309", "America/New_York")] });
    expect((await list(dst.ctx, "2026-03-09T03:59:00Z", "2026-03-09T04:00:00Z")).events).toHaveLength(1);
    expect((await list(dst.ctx, "2026-03-09T04:00:00Z", "2026-03-09T05:00:00Z")).events).toHaveLength(0);
    const skippedMidnight = setup((path) => path === "/calendars" ? { calendars: [{ uid: "main" }] } : { events: [day("20181104", "20181105", "America/Sao_Paulo")] });
    expect((await list(skippedMidnight.ctx, "2018-11-04T03:00:00Z", "2018-11-04T04:00:00Z")).events).toHaveLength(1);
    expect((await list(skippedMidnight.ctx, "2018-11-04T02:00:00Z", "2018-11-04T03:00:00Z")).events).toHaveLength(0);
  });

  it("rejects invalid dates and identifiers before requesting paths", async () => {
    const invalid = setup(() => ({ events: [{ ...entry, dateandtime: { start: "20260231T090000+1000", end: "20260301T100000+1000" } }] }));
    await expect(zohoCalendar.getEvent(invalid.ctx, { account: "test", calendar_id: "main", event_id: entry.uid })).rejects.toThrow("invalid event time");
    const badId = setup(() => ({ events: [entry] }));
    await expect(zohoCalendar.getEvent(badId.ctx, { account: "test", calendar_id: "..", event_id: "x" })).rejects.toThrow("valid calendar id");
    await expect(zohoCalendar.getEvent(badId.ctx, { account: "test", calendar_id: "main", event_id: ".." })).rejects.toThrow("valid event id");
    expect(badId.request).not.toHaveBeenCalled();
  });

  it("rounds the provider range outwards and retains only the earliest requested events plus one", async () => {
    const entries = [12, 10, 11, 9].map((hour) => ({ ...entry, uid: `event${hour}@example.test`, dateandtime: { start: `20261212T${String(hour).padStart(2, "0")}0000Z`, end: `20261212T${String(hour).padStart(2, "0")}3000Z`, timezone: "UTC" } }));
    const fake = setup(() => ({ events: entries }));
    const result = await zohoCalendar.listEvents(fake.ctx, { account: "test", calendar_id: "main", start: "2026-12-12T00:00:00.123Z", end: "2026-12-13T00:00:00.456Z", max_results: 2 });
    expect(result.events.map((e) => e.id)).toEqual(["event9@example.test", "event10@example.test", "event11@example.test"]);
    const range = JSON.parse(String(fake.request.mock.calls[0][3]?.query?.range));
    expect(range).toEqual({ start: "20261212T000000Z", end: "20261213T000001Z" });
  });
});

it("refuses a partial Zoho calendar snapshot even if the page is short", async () => {
  const { ctx } = setup(() => ({ events: [entry], has_more: true }));
  await expect(zohoCalendar.listEvents(ctx, { ...args, calendar_id: "main" })).rejects.toThrow(/incomplete/);
});
