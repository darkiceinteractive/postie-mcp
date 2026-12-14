import { describe, expect, it, vi } from "vitest";
import { originalSlot } from "../src/calendar-occurrence";
import { googleCalendar } from "../src/google-calendar";
import { outlookCalendar } from "../src/outlook-calendar";
import { zohoCalendar } from "../src/zoho-calendar";
import type { ToolCtx } from "../src/tools";

const args = { account: "test", calendar_id: "calendar", start: "2026-10-01T00:00:00Z", end: "2026-10-10T00:00:00Z", max_results: 50 };

describe("calendar occurrence projection", () => {
  it("normalizes offset instants while retaining all-day dates and refusing floating slots", () => {
    expect(originalSlot("2026-10-06T09:00:00+11:00")).toBe("2026-10-05T22:00:00.000Z");
    expect(originalSlot("2026-10-05T22:00:00Z")).toBe("2026-10-05T22:00:00.000Z");
    expect(originalSlot("2026-10-06")).toBe("2026-10-06");
    expect(originalSlot("2026-10-06T09:00:00")).toBeNull();
    expect(originalSlot("2026-02-30")).toBeNull();
    expect(originalSlot("2026-02-30T09:00:00Z")).toBeNull();
    expect(originalSlot("2026-10-05T22:00:00.1234567Z")).toBe("2026-10-05T22:00:00.1234567Z");
  });

  it("retains Google's original slot when an occurrence moves across the DST transition", async () => {
    const request = vi.fn().mockResolvedValue({ items: [{ id: "item", recurringEventId: "series", etag: "rev", status: "confirmed", originalStartTime: { dateTime: "2026-10-06T09:00:00+11:00", timeZone: "Australia/Sydney" }, start: { dateTime: "2026-10-07T09:00:00+11:00" }, end: { dateTime: "2026-10-07T10:00:00+11:00" } }] });
    const result = await googleCalendar.listEvents({ google: { request } } as unknown as ToolCtx, args);
    expect(result.events[0].occurrence).toEqual({ series_id: "series", original_start: "2026-10-05T22:00:00.000Z", original_timezone: "Australia/Sydney", kind: "occurrence", status: "active", revision: "rev" });
    expect(request.mock.calls[0][2].query.singleEvents).toBe("true");
  });

  it("requests and preserves Microsoft's exception and original UTC slot", async () => {
    const request = vi.fn().mockResolvedValue({ value: [{ id: "item", type: "exception", seriesMasterId: "series", originalStart: "2026-10-05T22:00:00Z", originalStartTimeZone: "Australia/Sydney", changeKey: "rev", isCancelled: false, start: { dateTime: "2026-10-06T22:00:00", timeZone: "UTC" }, end: { dateTime: "2026-10-06T23:00:00", timeZone: "UTC" } }] });
    const result = await outlookCalendar.listEvents({ graph: { request } } as unknown as ToolCtx, args);
    expect(result.events[0].occurrence).toEqual({ series_id: "series", original_start: "2026-10-05T22:00:00.000Z", original_timezone: "Australia/Sydney", kind: "exception", status: "active", revision: "rev" });
    expect(request.mock.calls[0][2].query.$select).toContain("originalStart");
  });

  it("retains Zoho's recurrence ID and does not invent one when absent", async () => {
    const event = { uid: "series", etag: 123, isallday: false, dateandtime: { start: "20261007T090000+1100", end: "20261007T100000+1100", timezone: "Australia/Sydney" } };
    const request = vi.fn().mockResolvedValue({ events: [{ ...event, recurrenceid: "20261005T220000Z" }, { ...event, uid: "unknown" }, { ...event, uid: "odd", recurrenceid: "unrecognised" }, { ...event, uid: "offset", recurrenceid: "20261006T090000+1100" }] });
    const result = await zohoCalendar.listEvents({ zoho: { request }, callBudget: 2 } as unknown as ToolCtx, args);
    expect(result.events[0].occurrence).toMatchObject({ series_id: "series", original_start: "2026-10-05T22:00:00.000Z", revision: "123" });
    expect(result.events[1].occurrence).toMatchObject({ series_id: null, original_start: null, kind: "unknown" });
    expect(result.events[2].occurrence).toMatchObject({ original_start: null, original_timezone: null, kind: "unknown" });
    expect(result.events[3].occurrence).toMatchObject({ original_start: "2026-10-05T22:00:00.000Z", original_timezone: "+11:00" });
    expect(request.mock.calls[0][3].query.byinstance).toBe(true);
  });
});
