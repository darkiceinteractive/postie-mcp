import { describe, expect, it, vi } from "vitest";
import type { ToolCtx } from "../src/tools";
import { GraphError } from "../src/graph";
import { GoogleApiError } from "../src/google-api";
import { ZohoError } from "../src/zoho-client";
import * as tasks from "../src/outlook-tasks";
import { outlookCalendar } from "../src/outlook-calendar";
import { googleCalendar } from "../src/google-calendar";
import { zohoCalendar } from "../src/zoho-calendar";

const account = "work";
const email = "user@example.test";
const period = { account, start: "2026-12-01T00:00:00Z", end: "2026-12-01T05:00:00Z" };
const view = { ...period, calendar_id: "main", max_results: 10 };
const availability = { ...period, duration_minutes: 30 };
const event = { account, event_id: "meeting" };

// Script unusual provider replies at the client boundary, including failed and ambiguous writes.
function client(provider: "microsoft" | "google" | "zoho", ...replies: unknown[]) {
  const request = vi.fn(async (...args: unknown[]) => {
    if (!replies.length) throw new Error("Unexpected extra request " + args.slice(0, 2).join(" "));
    const reply = replies.shift();
    if (reply instanceof Error) throw reply;
    return reply;
  });
  const key = provider === "microsoft" ? "graph" : provider;
  const ctx = { alias: account, email, provider, [key]: { request } } as unknown as ToolCtx;
  return { ctx, request };
}

const inbox = { id: "inbox", displayName: "Inbox", wellknownListName: "defaultList" };
const openTasks = { account, status: "open" as const, max_results: 20 };
const nextLists = "https://graph.example.test/v1.0/me/todo/lists?page=2";
const utc = (dateTime: string) => ({ dateTime, timeZone: "UTC" });

describe("Microsoft To Do", () => {
  it("follows the default list onto page two and stops looking as soon as it finds it", async () => {
    const { ctx, request } = client("microsoft",
      { value: [{ id: "other" }], "@odata.nextLink": nextLists },
      { value: [inbox], "@odata.nextLink": nextLists },
      { value: [{ id: "task" }], "@odata.nextLink": "more" });
    const result = await tasks.listTasks(ctx, openTasks);
    expect(result).toMatchObject({ more: true, tasks: [{ list_id: "inbox", id: "task" }] });
    expect(request.mock.calls.slice(1).map(call => call[1])).toEqual(["todo/lists?page=2", "todo/lists/inbox/tasks"]);
  });

  it("distinguishes exhausted discovery from a missing default and refuses an unrelated next page", async () => {
    const page = { value: [], "@odata.nextLink": nextLists };
    const limited = client("microsoft", page);
    await expect(tasks.listTasks(limited.ctx, { ...openTasks, pages: 1 })).rejects.toThrow(/request limit/);
    expect(limited.request).toHaveBeenCalledTimes(1);
    const absent = client("microsoft", { value: [] });
    await expect(tasks.createTask(absent.ctx, { account, title: "New" })).rejects.toThrow(/no default/);
    expect(absent.request).toHaveBeenCalledTimes(1);
    const invalid = client("microsoft", { ...page, "@odata.nextLink": nextLists.replace("/todo/lists", "/calendars") });
    await expect(tasks.listTaskLists(invalid.ctx, { account })).rejects.toThrow(/invalid task list page/);
    expect(invalid.request).toHaveBeenCalledTimes(1);
  });

  it("describes daily, weekly, monthly and annual repeats and omits an unknown pattern", async () => {
    const repeats = [
      { pattern: { type: "daily" }, range: { type: "endDate", endDate: "2027-01-01" } },
      { pattern: { type: "weekly", interval: 2, daysOfWeek: ["monday", "friday"] }, range: { type: "numbered", numberOfOccurrences: 4 } },
      { pattern: { type: "absoluteMonthly", dayOfMonth: 10 } },
      { pattern: { type: "relativeMonthly", daysOfWeek: ["monday"] } },
      { pattern: { type: "relativeMonthly", index: "last", daysOfWeek: ["friday"] } },
      { pattern: { type: "absoluteYearly" } },
      { pattern: { type: "relativeYearly", interval: 2 } },
      { pattern: { type: "unknown" } },
    ];
    const { ctx } = client("microsoft", inbox, { value: repeats.map((recurrence, i) => ({ id: String(i), recurrence })) });
    const result = await tasks.listTasks(ctx, { ...openTasks, list: "inbox" });
    expect(result.tasks.map(t => t.recurrence)).toEqual([
      "every day until 2027-01-01", "every 2 weeks on monday, friday, 4 times", "every month on day 10",
      "every month on the first monday", "every month on the last friday", "every year", "every 2 years", null,
    ]);
  });

  it("applies exclusive date bounds and text filtering to decoded HTML notes before limiting results", async () => {
    const item = { body: { contentType: "html", content: "<p>Tea&nbsp;&amp; coffee</p>" }, linkedResources: [{}, { webUrl: "https://example.test/item" }] };
    const value = ["04", "02", "01", "03"].map(day => ({ ...item, id: day, dueDateTime: utc("2026-12-" + day + "T00:00:00") }));
    const { ctx } = client("microsoft", inbox, { value: [...value, { ...item, id: "undated" }, { id: "unrelated", dueDateTime: value[1].dueDateTime }] });
    const filtered = await tasks.listTasks(ctx, { ...openTasks, list: "inbox", text: "TEA & coffee", due_after: "2026-12-01", due_before: "2026-12-04" });
    expect(filtered.tasks.map(t => t.id)).toEqual(["02", "03"]);
    expect(filtered.tasks[0]).toMatchObject({ link: "https://example.test/item", notes: expect.stringContaining("Tea & coffee") });
  });

  it("warns on unreadable mailbox time zone but refuses a date filter that would rely on it", async () => {
    const timed = { value: [{ id: "timed", dueDateTime: utc("2026-12-01T22:30:00") }] };
    const denied = new GraphError(403, "Denied");
    const { ctx } = client("microsoft", inbox, timed, denied, inbox, timed, denied);
    const args = { ...openTasks, list: "inbox" };
    expect(await tasks.listTasks(ctx, args)).toMatchObject({ note: expect.stringContaining("time zone"), tasks: [{ due: null, due_time: null }] });
    await expect(tasks.listTasks(ctx, { ...args, due_after: "2026-12-01" })).rejects.toThrow(/Cannot filter by due date/);
  });

  it("preserves the local due time across a date-only edit and re-reads the updated task", async () => {
    const zone = { value: "E. Australia Standard Time" };
    const before = { id: "old", dueDateTime: utc("2026-12-01T23:15:00") };
    const after = { ...before, dueDateTime: utc("2026-12-04T23:15:00"), importance: "high" };
    const { ctx, request } = client("microsoft", before, zone, {}, after, inbox, zone);
    const result = await tasks.updateTask(ctx, { account, list_id: inbox.id, task_id: "old", due: "2026-12-05", importance: "high" });
    expect(request.mock.calls[2]).toEqual(["PATCH", "todo/lists/inbox/tasks/old", {
      body: { importance: "high", dueDateTime: { dateTime: "2026-12-05T09:15:00", timeZone: zone.value } },
    }]);
    expect(result.task).toMatchObject({ due: "2026-12-05", due_time: "09:15", importance: "high" });
  });

  it.each([
    [new GraphError(403, "Denied"), "permission"],
    [{}, "no web link"],
  ] as const)("creates the task without a link and explains the omission for %s", async (reply, note) => {
    const { ctx, request } = client("microsoft", inbox, reply, { id: "new" });
    const result = await tasks.createTask(ctx, { account, list: inbox.id, title: "Check", notes: "Pending", parent_id: "parent", link_message_id: "message" });
    expect(result.note).toContain(note);
    expect(result.note).toContain("parent_id was ignored");
    expect(result.task.link).toBeNull();
    expect(request.mock.calls[2]).toEqual(["POST", "todo/lists/inbox/tasks", {
      textBody: true, body: { title: "Check", body: { content: "Pending", contentType: "text" } },
    }]);
  });

  it.each([[404, "No such message"], [503, "Unavailable"]] as const)("makes no task when the message lookup fails with %i", async (status, reason) => {
    const { ctx, request } = client("microsoft", inbox, new GraphError(status, "Unavailable"));
    await expect(tasks.createTask(ctx, { account, list: inbox.id, title: "New", link_message_id: "message" })).rejects.toThrow(reason);
    expect(request.mock.calls.map(call => call[0])).toEqual(["GET", "GET"]);
  });
});

const meeting = { id: event.event_id, start: utc("2026-12-01T01:00:00"), end: utc("2026-12-01T02:00:00") };
const nextView = "https://graph.example.test/v1.0/me/calendars/main/calendarView?page=2";

describe("Outlook Calendar", () => {
  it("follows a filtered view and stops as soon as the extra result proves there is more", async () => {
    const { ctx, request } = client("microsoft",
      { value: [{ ...meeting, subject: "Other" }, { ...meeting, isCancelled: true, subject: "Match" }], "@odata.nextLink": nextView },
      { value: [{ ...meeting, location: { displayName: "Match" } }, { ...meeting, id: "other", bodyPreview: "Match" }], "@odata.nextLink": nextView });
    const result = await outlookCalendar.listEvents(ctx, { ...view, max_results: 1, query: "match" });
    expect(result.events.map(e => e.id)).toEqual(["meeting", "other"]);
    expect(result.skipped).toBeUndefined();
    expect(request).toHaveBeenCalledTimes(2);
    expect(request.mock.calls[1]).toEqual(["GET", "/me/calendars/main/calendarView", expect.objectContaining({ query: { page: "2" } })]);
  });

  it.each([
    [{ value: null }, "invalid calendar list"],
    [{ value: [], "@odata.nextLink": nextView.replace("v1.0", "beta") }, "unexpected next page"],
    [new GraphError(404, "Gone"), "Calendar not found"],
    [new GraphError(403, "Denied"), "Denied"],
  ] as const)("rejects an incomplete or unavailable view with %s", async (reply, message) => {
    const { ctx, request } = client("microsoft", reply);
    await expect(outlookCalendar.listEvents(ctx, view)).rejects.toThrow(message);
    expect(request).toHaveBeenCalledTimes(1);
  });

  it.each([
    [{ pattern: { type: "weekly", interval: 2, daysOfWeek: ["Monday", "Friday"], firstDayOfWeek: "Sunday" }, range: { type: "numbered", numberOfOccurrences: 8 } }, "FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,FR;WKST=SU;COUNT=8"],
    [{ pattern: { type: "absoluteYearly", month: 12, dayOfMonth: 1 }, range: { type: "endDate", endDate: "2028-12-01" } }, "FREQ=YEARLY;INTERVAL=1;BYMONTH=12;BYMONTHDAY=1;UNTIL=20281201"],
    [{ pattern: { type: "relativeYearly", month: 2, daysOfWeek: ["Friday"], index: "last" } }, "FREQ=YEARLY;INTERVAL=1;BYMONTH=2;BYDAY=FR;BYSETPOS=-1"],
    [{ pattern: { type: "relativeMonthly", daysOfWeek: ["Monday"] } }, null],
    [{ pattern: { type: "unknown" } }, null],
  ] as const)("resolves a series exception using its master pattern %j", async (recurrence, rule) => {
    const { ctx, request } = client("microsoft", { ...meeting, type: "exception", seriesMasterId: "series/1" }, { recurrence });
    const result = await outlookCalendar.getEvent(ctx, event);
    expect(request.mock.calls[1][1]).toBe("events/series%2F1");
    expect(result.recurrence).toEqual(rule ? ["RRULE:" + rule] : null);
  });

  it("converts local wall times and reconstructs all-day dates when only a Windows zone is given", async () => {
    const local = { ...meeting, start: { ...meeting.start, timeZone: "Australia/Brisbane" }, end: { ...meeting.end, timeZone: "Australia/Brisbane" } };
    const day = { ...meeting, isAllDay: true, originalStartTimeZone: "AUS Eastern Standard Time", start: utc("2026-11-30T13:00:00"), end: utc("2026-12-01T13:00:00") };
    const { ctx } = client("microsoft", local, day, { ...local, start: { ...local.start, timeZone: "Unknown/Place" } });
    expect(await outlookCalendar.getEvent(ctx, event)).toMatchObject({ start: "2026-11-30T15:00:00Z", end: "2026-11-30T16:00:00Z" });
    expect(await outlookCalendar.getEvent(ctx, event)).toMatchObject({ start: "2026-12-01", end: "2026-12-02", timezone: null });
    await expect(outlookCalendar.getEvent(ctx, event)).rejects.toThrow(/cannot read/);
  });

  it("merges unsorted overlapping busy ranges and ignores declined and working-elsewhere events", async () => {
    const { ctx } = client("microsoft", { value: [
      { start: utc("2026-12-01T01:30:00"), end: utc("2026-12-01T03:00:00") }, meeting,
      { start: utc("2026-12-01T03:00:00"), end: utc("2026-12-01T04:00:00"), showAs: "workingElsewhere" },
      { start: utc("2026-12-01T04:00:00"), end: utc("2026-12-01T05:00:00"), responseStatus: { response: "declined" } },
    ] });
    expect(await outlookCalendar.findFreeTime(ctx, availability)).toEqual([
      { start: period.start, end: "2026-12-01T01:00:00Z" }, { start: "2026-12-01T03:00:00Z", end: period.end },
    ]);
  });

  it("refuses an isolated time zone change before writing", async () => {
    const { ctx, request } = client("microsoft");
    await expect(outlookCalendar.updateEvent(ctx, { ...event, timezone: "UTC" })).rejects.toThrow(/start and end/);
    expect(request).not.toHaveBeenCalled();
  });
});

describe("Google Calendar", () => {
  it.each([
    [403, "accessNotConfigured", "API is not enabled"],
    [403, "insufficientPermissions", "has not granted"],
    [404, "notFound", "could not find"],
    [410, "gone", "has been deleted"],
    [503, "unavailable", "Calendar error 503"],
  ] as const)("distinguishes %i %s on event reads", async (status, reason, message) => {
    const { ctx } = client("google", new GoogleApiError(status, "Unavailable", reason));
    await expect(googleCalendar.getEvent(ctx, event)).rejects.toThrow(message);
  });

  it("does not report availability if a selected calendar is inaccessible or missing", async () => {
    const { ctx } = client("google", { calendars: { a: { busy: [] }, b: { errors: [{ reason: "forbidden" }] } } }, { calendars: { a: { busy: [] } } });
    const args = { ...availability, calendar_ids: ["a", "b"] };
    await expect(googleCalendar.findFreeTime(ctx, args)).rejects.toThrow("busy times of b (forbidden)");
    await expect(googleCalendar.findFreeTime(ctx, args)).rejects.toThrow("busy times of b");
  });

  it("rejects malformed lists and cancelled event details", async () => {
    const { ctx } = client("google", { items: null }, { status: "cancelled" });
    await expect(googleCalendar.listEvents(ctx, view)).rejects.toThrow(/invalid event list/);
    await expect(googleCalendar.getEvent(ctx, event)).rejects.toThrow(/deleted/);
  });

  it("clears timed fields when switching to all day and deduplicates attendees case-insensitively", async () => {
    const day = { start: "2026-12-01", end: "2026-12-02" };
    const reply = { id: "meeting", start: { date: day.start }, end: { date: day.end } };
    const { ctx, request } = client("google", reply, reply, reply);
    await googleCalendar.updateEvent(ctx, { ...event, ...day, location: "", description: "", attendees: [email, email.toUpperCase()] });
    expect(request.mock.calls[1][2]).toMatchObject({ body: {
      start: { date: day.start, dateTime: null }, end: { date: day.end, dateTime: null },
      attendees: [{ email }], location: null, description: null,
    } });
    await expect(googleCalendar.updateEvent(ctx, { ...event, timezone: "UTC" })).rejects.toThrow(/all-day event/);
    expect(request.mock.calls.map(call => call[0])).toEqual(["GET", "PATCH", "GET"]);
  });

  it("responds only for the matching account when no self flag is present and refuses a non-attendee", async () => {
    const other = { email: "other@example.test" };
    const { ctx, request } = client("google", { attendees: [other, { email: email.toUpperCase() }] }, {}, { attendees: [other] });
    await googleCalendar.respondEvent(ctx, { ...event, response: "tentative" });
    expect(request.mock.calls[1][2]).toMatchObject({ body: { attendeesOmitted: true, attendees: [{ email: email.toUpperCase(), responseStatus: "tentative" }] } });
    await expect(googleCalendar.respondEvent(ctx, { ...event, response: "accept" })).rejects.toThrow(/not an attendee/);
    expect(request.mock.calls.map(call => call[0])).toEqual(["GET", "PATCH", "GET"]);
  });
});

const main = { calendars: [{ uid: "main", isdefault: true }] };
const zEvent = { uid: "meeting", isallday: false, dateandtime: { start: "20261201T010000Z", end: "20261201T020000Z" } };

describe("Zoho Calendar", () => {
  it("reports skipped calendars and deduplicates matching occurrences within a limited search", async () => {
    const instance = { ...zEvent, title: "Review", recurrenceid: zEvent.dateandtime.start };
    const { ctx, request } = client("zoho", { calendars: [...main.calendars, { uid: "other" }] }, { events: [instance, instance, { ...zEvent, uid: "unrelated" }] });
    const result = await zohoCalendar.listEvents({ ...ctx, callBudget: 2 }, { ...period, max_results: 10, query: "review" });
    expect(result.events.map(e => e.id)).toEqual(["meeting"]);
    expect(result.skipped).toEqual({ calendars: 1 });
    expect(request).toHaveBeenCalledTimes(2);
  });

  it("refuses a denied read, an invalid calendar id and an ambiguous event result", async () => {
    const { ctx } = client("zoho", new ZohoError(403, "Denied"), { calendars: [{ uid: "" }] }, { events: [zEvent, zEvent] });
    await expect(zohoCalendar.listCalendars(ctx, { account })).rejects.toThrow(/status 403/);
    await expect(zohoCalendar.listCalendars(ctx, { account })).rejects.toThrow(/invalid calendar/);
    await expect(zohoCalendar.getEvent(ctx, { ...event, calendar_id: "main" })).rejects.toThrow(/did not return one event/);
  });

  it("never guesses a destination for a write when no primary calendar is identified", async () => {
    const missing = { calendars: [{ uid: "other" }] };
    const { ctx, request } = client("zoho", missing, missing, missing, missing);
    await expect(zohoCalendar.createEvent(ctx, { ...period, title: "New" })).rejects.toThrow(/main calendar/);
    await expect(zohoCalendar.updateEvent(ctx, { ...event, title: "New" })).rejects.toThrow(/main calendar/);
    await expect(zohoCalendar.deleteEvent(ctx, event)).rejects.toThrow(/main calendar/);
    await expect(zohoCalendar.respondEvent(ctx, { ...event, response: "decline" })).rejects.toThrow(/main calendar/);
    expect(request.mock.calls.map(call => call[1])).toEqual(["GET", "GET", "GET", "GET"]);
  });

  it("does not retry an ambiguous create, mismatched update or unconfirmed deletion", async () => {
    const { ctx, request } = client("zoho", main, { events: [] }, main, { events: [zEvent] }, { events: [{ ...zEvent, uid: "other" }] },
      main, { events: [{ ...zEvent, etag: "17" }] }, { events: [{ ...zEvent, estatus: "active" }] });
    await expect(zohoCalendar.createEvent(ctx, { account, title: "New", start: "2026-12-01", end: "2026-12-02" })).rejects.toThrow(/did not confirm one event/);
    await expect(zohoCalendar.updateEvent(ctx, { ...event, ...period, timezone: "UTC", location: "", description: "" })).rejects.toThrow(/did not confirm the change/);
    await expect(zohoCalendar.deleteEvent(ctx, event)).rejects.toThrow(/did not confirm deletion/);
    expect(request.mock.calls.map(call => call[1])).toEqual(["GET", "POST", "GET", "GET", "PATCH", "GET", "GET", "DELETE"]);
    expect(request.mock.calls[7][3]).toEqual({ once: true, query: { eventdata: JSON.stringify({ uid: "meeting", etag: "17" }) } });
  });

  it("withholds deletion when the current event version is missing", async () => {
    const { ctx, request } = client("zoho", { events: [zEvent] });
    await expect(zohoCalendar.deleteEvent(ctx, { ...event, calendar_id: "main" })).rejects.toThrow(/current event version/);
    expect(request.mock.calls.map(call => call[1])).toEqual(["GET"]);
  });

  it("rejects unordered endpoints or missing types in a busy interval", async () => {
    const invalid = { startTime: "20261201T020000Z", endTime: "20261201T010000Z" };
    const { ctx } = client("zoho", { freebusy: [{ ...invalid, fbtype: "busy" }] }, { freebusy: [invalid] });
    await expect(zohoCalendar.findFreeTime(ctx, availability)).rejects.toThrow(/invalid free\/busy interval/);
    await expect(zohoCalendar.findFreeTime(ctx, availability)).rejects.toThrow(/invalid free\/busy interval/);
  });
});
