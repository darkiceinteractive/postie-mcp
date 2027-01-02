// Google Calendar for the calendar tools: the CalendarApi that calendar-tools.ts calls for Google accounts.
// It maps Calendar API v3 resources to the one CalendarEvent shape and sends requests through GoogleApiClient (google-api.ts).
// Arguments arrive validated by the row's zod input. Whether the tool may run is decided in hub.ts.

import type {
  Attendee,
  CalendarApi,
  CalendarEvent,
  CalendarInfo,
  CreateEventArgs,
  DeleteEventArgs,
  FindFreeTimeArgs,
  GetEventArgs,
  ListCalendarsArgs,
  ListEventsArgs,
  RespondEventArgs,
  Skipped,
  TimeRange,
  UpdateEventArgs,
} from "./calendar-tools";
import { GoogleApiError, type GoogleApiClient } from "./google-api";
import type { ToolCtx } from "./tools";
import { ToolError, bareAddress } from "./tool-common";
import { originalSlot } from "./calendar-occurrence";

// events.list is one request per calendar. ctx.callBudget caps the calendars read as well; this is the cap when the budget is large.
const MAX_CALENDARS = 25;
const MAX_CALENDAR_PAGES = 10;
const MAX_EVENT_PAGES = 5;

interface GTime {
  date?: string;
  dateTime?: string;
  timeZone?: string;
}
interface GAttendee {
  email?: string;
  displayName?: string;
  responseStatus?: string;
  self?: boolean;
  comment?: string;
}
interface GEvent {
  id: string;
  status?: string;
  summary?: string;
  description?: string;
  location?: string;
  start?: GTime;
  end?: GTime;
  attendees?: GAttendee[];
  attendeesOmitted?: boolean;
  organizer?: { email?: string; displayName?: string; self?: boolean };
  recurrence?: string[];
  htmlLink?: string;
  recurringEventId?: string;
  originalStartTime?: GTime;
  etag?: string;
}
interface GCalendarListEntry {
  id: string;
  summary?: string;
  summaryOverride?: string;
  primary?: boolean;
  accessRole?: string;
  timeZone?: string;
}

// The Hub puts the client on the context as `google`. It is read through this type so this file does not depend on ToolCtx declaring it.
const clientOf = (ctx: ToolCtx): GoogleApiClient => {
  const google = (ctx as ToolCtx & { google?: GoogleApiClient }).google;
  if (!google) throw new ToolError("Google Calendar is not available for this account");
  return google;
};

function explain(e: GoogleApiError): string {
  if (e.reason === "accessNotConfigured") return "Google Calendar refused the request: the Google Calendar API is not enabled in the Google project this server uses";
  if (e.status === 403 && /insufficient/i.test(`${e.reason ?? ""} ${e.message}`)) return "Google Calendar refused the request: this account has not granted the calendar permission. Add the account again with Calendar ticked";
  if (e.status === 404) return "Google Calendar could not find that calendar or event";
  if (e.status === 410) return "That event has been deleted";
  return `Google Calendar error ${e.status}: ${e.message}`;
}

async function call<T = any>(g: GoogleApiClient, method: string, path: string, opts: { query?: Record<string, string | number | undefined>; body?: unknown } = {}): Promise<T> {
  try {
    return await g.request<T>(method, path, opts);
  } catch (e) {
    if (e instanceof GoogleApiError) throw new ToolError(explain(e), { cause: e });
    throw e;
  }
}

const eventsPath = (calendar: string) => `/calendar/v3/calendars/${encodeURIComponent(calendar)}/events`;
const eventPath = (calendar: string, id: string) => `${eventsPath(calendar)}/${encodeURIComponent(id)}`;

const isDate = (s: string) => !s.includes("T");

/** Offset of an ISO 8601 date-time in minutes. Z is 0. */
function offsetMinutes(s: string): number {
  const m = /([+-])(\d{2}):?(\d{2})?$/.exec(s);
  if (!m) return 0;
  return (m[1] === "-" ? -1 : 1) * (Number(m[2]) * 60 + Number(m[3] ?? 0));
}

/** Formats an instant as an ISO 8601 date-time with the given offset in minutes, without milliseconds. */
function isoAt(ms: number, offset: number): string {
  const local = new Date(ms + offset * 60_000).toISOString().slice(0, 19);
  const abs = Math.abs(offset);
  return `${local}${offset < 0 ? "-" : "+"}${String(Math.floor(abs / 60)).padStart(2, "0")}:${String(abs % 60).padStart(2, "0")}`;
}

// Google wants RFC 3339 (+hh:mm). Rewriting through isoAt keeps the instant and the offset the caller gave and fixes the form.
function rfc3339(s: string): string {
  const ms = Date.parse(s);
  if (Number.isNaN(ms)) throw new ToolError(`Not a valid date-time: ${s}`);
  return isoAt(ms, offsetMinutes(s));
}

const utc = (s: string) => new Date(Date.parse(s)).toISOString();

const RESPONSE: Record<string, Attendee["response"]> = {
  accepted: "accepted",
  tentative: "tentative",
  declined: "declined",
  needsAction: "needs_action",
};

function toEvent(e: GEvent, calendar: string, calendarZone: string | null): CalendarEvent {
  const allDay = Boolean(e.start?.date);
  return {
    id: e.id,
    calendar,
    occurrence: {
      series_id: e.recurringEventId ?? null,
      original_start: originalSlot(e.originalStartTime?.date ?? e.originalStartTime?.dateTime),
      original_timezone: e.originalStartTime?.timeZone ?? null,
      kind: e.recurringEventId ? "occurrence" : e.recurrence?.length ? "series" : "unknown",
      status: e.status === "cancelled" ? "cancelled" : e.status === "confirmed" || e.status === "tentative" ? "active" : "unknown",
      revision: e.etag ?? null,
    },
    title: e.summary ?? "",
    start: (allDay ? e.start?.date : e.start?.dateTime) ?? "",
    end: (allDay ? e.end?.date : e.end?.dateTime) ?? "",
    timezone: allDay ? null : (e.start?.timeZone ?? calendarZone),
    all_day: allDay,
    location: e.location || null,
    description: e.description || null,
    attendees: (e.attendees ?? []).flatMap((a) => (a.email ? [{ email: a.email, name: a.displayName ?? null, response: RESPONSE[a.responseStatus ?? ""] ?? "needs_action" }] : [])),
    organiser: e.organizer?.email ? { email: e.organizer.email, name: e.organizer.displayName ?? null } : null,
    recurrence: e.recurrence?.length ? e.recurrence : null,
    link: e.htmlLink ?? null,
  };
}

// Google replaces the whole list, so a guest who stays is sent as stored: answer, comment, optional and room settings included.
function attendeeList(raw: string[], stored: GAttendee[] = []): GAttendee[] {
  const seen = new Set<string>();
  const out: GAttendee[] = [];
  for (const item of raw) {
    const email = bareAddress(item);
    if (!/^[^\s@<>,;]+@[^\s@<>,;]+$/.test(email)) throw new ToolError(`Not a valid attendee address: ${item}`);
    if (seen.has(email.toLowerCase())) continue;
    seen.add(email.toLowerCase());
    out.push(stored.find((x) => x.email?.toLowerCase() === email.toLowerCase()) ?? { email });
  }
  return out;
}

// A timed event keeps the offset the caller gave and, when asked, the zone it is kept in. `clear` is for PATCH, where
// the other form of the time must be removed explicitly when an event changes between all-day and timed.
function timePart(value: string, zone: string | undefined, clear: boolean): Record<string, unknown> {
  if (isDate(value)) return { date: value, ...(clear ? { dateTime: null } : {}) };
  return { dateTime: rfc3339(value), ...(zone ? { timeZone: zone } : {}), ...(clear ? { date: null } : {}) };
}

// Reads the calendar list a page per call, at most `maxPages` calls. `more` says the list goes on past what was read.
async function calendarList(g: GoogleApiClient, maxPages: number): Promise<{ items: GCalendarListEntry[]; more: boolean; calls: number }> {
  const items: GCalendarListEntry[] = [];
  let pageToken: string | undefined;
  let calls = 0;
  while (calls < Math.min(MAX_CALENDAR_PAGES, maxPages)) {
    const res = await call<{ items?: GCalendarListEntry[]; nextPageToken?: string }>(g, "GET", "/calendar/v3/users/me/calendarList", { query: { maxResults: 250, pageToken } });
    calls++;
    items.push(...(res.items ?? []));
    pageToken = res.nextPageToken;
    if (!pageToken) return { items, more: false, calls };
  }
  return { items, more: true, calls };
}

const budgetOf = (ctx: ToolCtx) => Math.max(2, ctx.callBudget ?? Infinity);

async function storedEvent(ctx: ToolCtx, a: GetEventArgs): Promise<GEvent> {
  const e = await call<GEvent>(clientOf(ctx), "GET", eventPath(a.calendar_id ?? "primary", a.event_id));
  if (e.status === "cancelled") throw new ToolError("That event has been deleted");
  return e;
}

/** Free ranges of at least `minutes` inside [start, end], from busy ranges that may overlap, touch or reach outside the window. */
export function freeRanges(busy: { start: string; end: string }[], start: string, end: string, minutes: number): TimeRange[] {
  const from = Date.parse(start);
  const to = Date.parse(end);
  const offset = offsetMinutes(start);
  const taken = busy
    .map((b) => [Math.max(Date.parse(b.start), from), Math.min(Date.parse(b.end), to)] as const)
    .filter(([s, e]) => e > s)
    .sort((a, b) => a[0] - b[0]);
  const free: TimeRange[] = [];
  const min = minutes * 60_000;
  let cursor = from;
  for (const [s, e] of taken) {
    if (s - cursor >= min) free.push({ start: isoAt(cursor, offset), end: isoAt(s, offset) });
    cursor = Math.max(cursor, e);
  }
  if (to - cursor >= min) free.push({ start: isoAt(cursor, offset), end: isoAt(to, offset) });
  return free;
}

export const googleCalendar: CalendarApi = {
  async listCalendars(ctx: ToolCtx, _a: ListCalendarsArgs): Promise<{ calendars: CalendarInfo[]; skipped?: Skipped }> {
    const { items, more } = await calendarList(clientOf(ctx), budgetOf(ctx));
    const calendars = items.map((c) => ({
      id: c.id,
      name: c.summaryOverride ?? c.summary ?? c.id,
      primary: Boolean(c.primary),
      can_edit: c.accessRole === "owner" || c.accessRole === "writer",
      timezone: c.timeZone ?? null,
    }));
    return more ? { calendars, skipped: { calendars: 0, more_calendars: true } } : { calendars };
  },

  async listEvents(ctx: ToolCtx, a: ListEventsArgs): Promise<{ events: CalendarEvent[]; skipped?: Skipped }> {
    const g = clientOf(ctx);
    let left = budgetOf(ctx);
    let ids = a.calendar_id ? [a.calendar_id] : [];
    let skipped: Skipped | undefined;
    if (!a.calendar_id) {
      // One call is kept back so at least the primary calendar's events are read.
      const list = await calendarList(g, left - 1);
      left -= list.calls;
      // A calendar shared as free/busy only cannot list events, so it is left out of the sweep.
      const readable = list.items.filter((c) => c.accessRole !== "freeBusyReader").sort((x, y) => Number(Boolean(y.primary)) - Number(Boolean(x.primary)));
      ids = readable.slice(0, Math.min(MAX_CALENDARS, left)).map((c) => c.id);
      const notRead = readable.length - ids.length;
      if (notRead > 0 || list.more) skipped = { calendars: notRead, ...(list.more && { more_calendars: true }) };
    }
    // The calls left are shared out evenly, the spare ones to the first calendars, so the primary calendar is read furthest.
    const pagesFor = (i: number) => Math.min(MAX_EVENT_PAGES, Math.floor(left / ids.length) + (i < left % ids.length ? 1 : 0));
    const perCalendar = await Promise.all(
      ids.map(async (id, i) => {
        const events: CalendarEvent[] = [];
        let unreadable = 0;
        let pageToken: string | undefined;
        // One more than asked for, so the row can tell whether there are more events than max_results.
        const want = a.max_results + 1;
        // Google may return a short or empty page while more events match.
        for (let page = 0; page < pagesFor(i); page++) {
          const res = await call<{ items?: GEvent[]; timeZone?: string; nextPageToken?: string }>(g, "GET", eventsPath(id), {
            query: { timeMin: utc(a.start), timeMax: utc(a.end), singleEvents: "true", orderBy: "startTime", maxResults: want, q: a.query, pageToken },
          });
          if (!Array.isArray(res.items)) throw new ToolError("Google Calendar returned an invalid event list");
          for (const e of res.items) {
            if (e.status === "cancelled") continue;
            const event = toEvent(e, id, res.timeZone ?? null);
            if (Number.isNaN(Date.parse(event.start)) || Number.isNaN(Date.parse(event.end))) unreadable++;
            else events.push(event);
          }
          pageToken = res.nextPageToken;
          if (!pageToken || events.length >= want) break;
        }
        return { events, more: !!pageToken && events.length < want, unreadable };
      }),
    );
    const cutShort = perCalendar.filter(x => x.more).length;
    if (cutShort) skipped = { ...(skipped ?? { calendars: 0 }), cut_short: cutShort };
    const unreadable = perCalendar.reduce((n, x) => n + x.unreadable, 0);
    if (unreadable) skipped = { ...(skipped ?? { calendars: 0 }), unreadable };
    return { events: perCalendar.flatMap(x => x.events), ...(skipped && { skipped }) };
  },

  async getEvent(ctx: ToolCtx, a: GetEventArgs): Promise<CalendarEvent> {
    return toEvent(await storedEvent(ctx, a), a.calendar_id ?? ctx.email, null);
  },

  async involvesOthers(ctx: ToolCtx, a: GetEventArgs): Promise<boolean> {
    const e = await storedEvent(ctx, a);
    // A person with no address may be anyone, so only `self` says it is the owner.
    const other = (x: { email?: string; self?: boolean }) => (x.email ? x.email.toLowerCase() !== ctx.email.toLowerCase() : x.self !== true);
    // On a secondary calendar the organiser is the calendar's own address, which only `self` tells apart from another person.
    return e.attendeesOmitted === true || (e.attendees ?? []).some(other) || (!!e.organizer && e.organizer.self !== true && other(e.organizer));
  },

  async findFreeTime(ctx: ToolCtx, a: FindFreeTimeArgs): Promise<TimeRange[]> {
    const ids = a.calendar_ids ?? [ctx.email];
    const res = await call<{ calendars?: Record<string, { busy?: { start: string; end: string }[]; errors?: { reason?: string }[] }> }>(clientOf(ctx), "POST", "/calendar/v3/freeBusy", {
      body: { timeMin: utc(a.start), timeMax: utc(a.end), items: ids.map((id) => ({ id })) },
    });
    const busy: { start: string; end: string }[] = [];
    for (const id of ids) {
      const c = res.calendars?.[id];
      if (!c || c.errors?.length) throw new ToolError(`Google Calendar could not read the busy times of ${id}${c?.errors?.[0]?.reason ? ` (${c.errors[0].reason})` : ""}`);
      busy.push(...(c.busy ?? []));
    }
    return freeRanges(busy, a.start, a.end, a.duration_minutes);
  },

  async createEvent(ctx: ToolCtx, a: CreateEventArgs): Promise<CalendarEvent> {
    const calendar = a.calendar_id ?? "primary";
    const body: Record<string, unknown> = {
      summary: a.title,
      start: timePart(a.start, a.timezone, false),
      end: timePart(a.end, a.timezone, false),
      ...(a.location !== undefined ? { location: a.location } : {}),
      ...(a.description !== undefined ? { description: a.description } : {}),
      ...(a.attendees?.length ? { attendees: attendeeList(a.attendees) } : {}),
    };
    const e = await call<GEvent>(clientOf(ctx), "POST", eventsPath(calendar), { query: { sendUpdates: "all" }, body });
    return toEvent(e, a.calendar_id ?? ctx.email, null);
  },

  async updateEvent(ctx: ToolCtx, a: UpdateEventArgs): Promise<CalendarEvent> {
    const g = clientOf(ctx);
    const calendar = a.calendar_id ?? "primary";
    const body: Record<string, unknown> = {};
    if (a.title !== undefined) body.summary = a.title;
    // An empty string clears the field; Google clears a field set to null.
    if (a.location !== undefined) body.location = a.location === "" ? null : a.location;
    if (a.description !== undefined) body.description = a.description === "" ? null : a.description;
    if (a.attendees !== undefined) body.attendees = attendeeList(a.attendees, a.attendees.length ? (await storedEvent(ctx, a)).attendees : []);
    if (a.start !== undefined && a.end !== undefined) {
      body.start = timePart(a.start, a.timezone, true);
      body.end = timePart(a.end, a.timezone, true);
    } else if (a.timezone !== undefined) {
      // A zone alone changes how the event is kept, not when it happens, so the stored times are sent back with the new zone.
      const current = await call<GEvent>(g, "GET", eventPath(calendar, a.event_id));
      if (!current.start?.dateTime || !current.end?.dateTime) throw new ToolError("An all-day event has no time zone to change");
      body.start = { dateTime: current.start.dateTime, timeZone: a.timezone };
      body.end = { dateTime: current.end.dateTime, timeZone: a.timezone };
    }
    const e = await call<GEvent>(g, "PATCH", eventPath(calendar, a.event_id), { query: { sendUpdates: "all" }, body });
    return toEvent(e, a.calendar_id ?? ctx.email, null);
  },

  async deleteEvent(ctx: ToolCtx, a: DeleteEventArgs): Promise<void> {
    await call(clientOf(ctx), "DELETE", eventPath(a.calendar_id ?? "primary", a.event_id), { query: { sendUpdates: "all" } });
  },

  async respondEvent(ctx: ToolCtx, a: RespondEventArgs): Promise<void> {
    const g = clientOf(ctx);
    const calendar = a.calendar_id ?? "primary";
    const event = await call<GEvent>(g, "GET", eventPath(calendar, a.event_id));
    const me = event.attendees?.find((x) => x.self) ?? event.attendees?.find((x) => x.email?.toLowerCase() === ctx.email.toLowerCase());
    if (!me?.email) throw new ToolError("This account is not an attendee of that event, so there is no invitation to answer");
    const responseStatus = { accept: "accepted", tentative: "tentative", decline: "declined" }[a.response];
    // Only this account's own entry is sent, with attendeesOmitted, so the rest of the guest list is left as it is.
    await call(g, "PATCH", eventPath(calendar, a.event_id), {
      query: { sendUpdates: "all" },
      body: { attendees: [{ email: me.email, responseStatus, ...(a.comment ? { comment: a.comment } : {}) }], attendeesOmitted: true },
    });
  },
};
