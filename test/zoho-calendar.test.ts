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

  it("exposes only documented read handlers and keeps grants separate", () => {
    const rows = Object.fromEntries(CALENDAR_TOOLS.map((row) => [row.name, row]));
    expect(rows.list_calendars.zohoScope).toBe(ZOHO_CALENDAR_SCOPES.calendar);
    expect(rows.list_events.zohoScope).toBe(ZOHO_CALENDAR_SCOPES.events);
    expect(rows.get_event.zoho).toBeTypeOf("function");
    expect(rows.find_free_time.zoho).toBeUndefined();
    expect(rows.create_event.zoho).toBeUndefined();
    expect(hasZohoScope([ZOHO_CALENDAR_SCOPES.calendar], ZOHO_CALENDAR_SCOPES.events)).toBe(false);
    expect(hasZohoScope(["ZohoCalendar.event.ALL"], ZOHO_CALENDAR_SCOPES.events)).toBe(true);
    expect(rows.list_events.requiredScopes?.("zoho", { account: "test" })).toEqual([ZOHO_CALENDAR_SCOPES.calendar]);
    expect(rows.get_event.requiredScopes?.("zoho", { calendar_id: "main" })).toEqual([]);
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
