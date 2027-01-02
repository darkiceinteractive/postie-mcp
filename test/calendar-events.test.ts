import { untrusted } from "../src/tool-common";
import { describe, expect, it } from "vitest";
import { calendarBinding, calendarPollArgs, calendarSnapshot, decodeCalendarCursor, encodeCalendarCursor } from "../src/calendar-events";
import { googleCalendar } from "../src/google-calendar";
import type { ToolCtx } from "../src/tools";

const args = { account: "work", calendar_id: "cal", start: "2026-12-14T00:00:00Z", end: "2026-12-21T00:00:00Z" };
const event = (id: string) => ({ id, calendar: "cal", title: "Private title", start: "2026-12-15T01:00:00Z", end: "2026-12-15T02:00:00Z", timezone: null, all_day: false, location: null, description: "Private description", attendees: [], organiser: null, recurrence: null, link: null });
describe("calendar snapshot cursors", () => {
  it("binds a content-free cursor to stable account, provider and fixed window", async () => {
    const binding = await calendarBinding("google", "stable-id", args);
    const snapshot = await calendarSnapshot({ more: false, events: [event("a")] });
    const cursor = await encodeCalendarCursor(binding, snapshot, 0);
    expect(JSON.stringify({ cursor })).not.toContain("Private");
    expect((await decodeCalendarCursor(cursor, binding))?.s).toBe(snapshot);
    for (const altered of [await calendarBinding("microsoft", "stable-id", args), await calendarBinding("google", "other", args), await calendarBinding("google", "stable-id", { ...args, calendar_id: "other" }), await calendarBinding("google", "stable-id", { ...args, end: "2026-12-20T00:00:00Z" })]) await expect(decodeCalendarCursor(cursor, altered)).rejects.toThrow();
    await expect(decodeCalendarCursor("bad!", binding)).rejects.toThrow();
  });
  it("normalises provider order but detects changes and refuses partial snapshots", async () => {
    const a = event("a"), b = event("b");
    expect(await calendarSnapshot({ more: false, events: [a, b] })).toBe(await calendarSnapshot({ more: false, events: [b, a] }));
    expect(await calendarSnapshot({ more: false, events: [a] })).not.toBe(await calendarSnapshot({ more: false, events: [{ ...a, title: "Edited" }] }));
    await expect(calendarSnapshot({ more: true, events: [a] })).rejects.toThrow(/incomplete/);
    await expect(calendarSnapshot({ more: false, truncated: "short", events: [a] })).rejects.toThrow(/incomplete/);
  });
  it("requires a named account, calendar and a fixed seven-day window", () => {
    expect(calendarPollArgs(args)).toEqual(args);
    for (const change of [{ account: "all" }, { account: "default" }, { calendar_id: "" }, { end: "2026-12-22T00:00:00Z" }, { extra: "x" }]) expect(() => calendarPollArgs({ ...args, ...change })).toThrow();
  });
  it("marks a Google page token as incomplete even when the page is short", async () => {
    const ctx = { google: { request: async () => ({ items: [], nextPageToken: "more" }) }, callBudget: 36 } as unknown as ToolCtx;
    const result = await googleCalendar.listEvents(ctx, { ...args, max_results: 250 });
    expect(result.skipped?.cut_short).toBe(1);
  });
});

it("does not treat a renamed Postie account as a calendar edit", async () => {
  const snapshot = (alias: string, body: string) => calendarSnapshot({ more: false, events: [{ ...event("a"), description: untrusted(alias, "a", body) }] });
  expect(await snapshot("old", "Meeting")).toEqual(await snapshot("new", "Meeting"));
  expect(await snapshot("old", "Meeting")).not.toEqual(await snapshot("new", "Rescheduled"));
});
