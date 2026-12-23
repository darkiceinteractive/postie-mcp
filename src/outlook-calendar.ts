// Microsoft Graph version of the calendar tools: the CalendarApi that calendar-tools.ts uses for Outlook.com and Microsoft 365 accounts.
// Whether a tool may run is decided in hub.ts; the rows in calendar-tools.ts add the account and wrap descriptions with untrusted().
// Only `import type` from calendar-tools.ts: it will import this file for its values.
//
// Times: GraphClient sends no outlook.timezone preference, so Graph answers in UTC. Timed events are shown in the event's own
// zone when Graph names it as an IANA zone, and in UTC otherwise. All-day events come back as the instant of their local midnight,
// so their dates are read in the event's zone, or worked out from the hour when the zone is not an IANA name (see allDayDate).
import type {
  CalendarApi,
  CalendarEvent,
  CalendarInfo,
  CreateEventArgs,
  FindFreeTimeArgs,
  ListEventsArgs,
  Person,
  Skipped,
  TimeRange,
  UpdateEventArgs,
} from "./calendar-tools";
import { GraphError, type GraphClient } from "./graph";
import { recipient } from "./outlook-tools";
import { ToolError } from "./tool-common";
import type { ToolCtx } from "./tools";
import { originalSlot } from "./calendar-occurrence";

type GTime = { dateTime: string; timeZone: string };
type GAddress = { emailAddress?: { name?: string; address?: string } };
type GRecurrence = {
  pattern?: { type?: string; interval?: number; month?: number; dayOfMonth?: number; daysOfWeek?: string[]; firstDayOfWeek?: string; index?: string };
  range?: { type?: string; endDate?: string; numberOfOccurrences?: number };
};
type GEvent = {
  id: string;
  subject?: string | null;
  start: GTime;
  end: GTime;
  isAllDay?: boolean;
  isCancelled?: boolean;
  location?: { displayName?: string };
  body?: { content?: string };
  bodyPreview?: string;
  attendees?: (GAddress & { status?: { response?: string } })[];
  organizer?: GAddress;
  webLink?: string;
  originalStartTimeZone?: string;
  recurrence?: GRecurrence | null;
  type?: string;
  seriesMasterId?: string;
  originalStart?: string;
  changeKey?: string;
  showAs?: string;
  responseStatus?: { response?: string };
  calendar?: { id?: string };
};
type GCalendar = { id: string; name?: string; isDefaultCalendar?: boolean; canEdit?: boolean };
type Page<T> = { value?: T[]; "@odata.nextLink"?: string };

const enc = encodeURIComponent;
const LIST_FIELDS = "id,subject,start,end,isAllDay,isCancelled,location,bodyPreview,attendees,organizer,webLink,originalStartTimeZone,recurrence,type,seriesMasterId,originalStart,changeKey";
const BUSY_FIELDS = "start,end,showAs,isCancelled,responseStatus";
const PAGE_SIZE = 250;
const MAX_PAGES = 5;
// Each calendar is at least one request. ctx.callBudget caps the calendars and pages read as well; this is the cap when the budget is large.
const MAX_CALENDARS = 25;

// The handlers here run only for Microsoft accounts, where hub.ts sets ctx.graph.
const graph = (ctx: ToolCtx): GraphClient => {
  if (!ctx.graph) throw new ToolError("This tool needs a Microsoft account");
  return ctx.graph;
};

const missing = (what: string) => (e: unknown): never => {
  if (e instanceof GraphError && e.status === 404) throw new ToolError(`${what} not found`);
  throw e;
};

/** Reads every page up to `max`, keeping what `accept` lets through. Stops early once `want` items are held. `calls` is the pages read. */
async function pages<T>(
  g: GraphClient,
  path: string,
  query: Record<string, string | number>,
  opts: { max: number; want?: number; accept?: (x: T) => boolean; budget?: { remaining: number } },
): Promise<{ items: T[]; more: boolean; calls: number }> {
  const items: T[] = [];
  let at = path;
  let q = query;
  let calls = 0;
  while (calls < opts.max) {
    if (opts.budget) {
      if (opts.budget.remaining < 1) return { items, more: true, calls };
      opts.budget.remaining--;
    }
    const res = await g.request<Page<T>>("GET", at, { query: q, textBody: true, retryOnThrottle: false });
    calls++;
    if (!Array.isArray(res.value)) throw new ToolError("Microsoft Graph returned an invalid calendar list");
    for (const x of res.value) if (!opts.accept || opts.accept(x)) items.push(x);
    const next = res["@odata.nextLink"];
    if (!next) return { items, more: false, calls };
    if (items.length >= (opts.want ?? Infinity)) return { items, more: true, calls };
    // Only the path and query of the link are used, never its host, so a link cannot send the token elsewhere.
    const u = new URL(next);
    if (!u.pathname.startsWith("/v1.0/")) throw new ToolError("Microsoft Graph sent an unexpected next page link");
    at = u.pathname.slice("/v1.0".length);
    q = Object.fromEntries(u.searchParams);
  }
  return { items, more: true, calls };
}

// ---- Times ----

const pad = (n: number, w = 2) => String(n).padStart(w, "0");
const formats = new Map<string, Intl.DateTimeFormat>();

function validZone(tz: string): boolean {
  try {
    new Intl.DateTimeFormat("en-US", { timeZone: tz });
    return true;
  } catch {
    return false;
  }
}

/** An IANA zone name, or null when Graph names the zone some other way (a Windows name such as "AUS Eastern Standard Time"). */
const ianaZone = (tz: string | undefined): string | null => (tz && validZone(tz) ? tz : null);

/** Offset of `tz` from UTC at that instant, in minutes. */
function zoneOffset(ms: number, tz: string): number {
  let f = formats.get(tz);
  if (!f) formats.set(tz, (f = new Intl.DateTimeFormat("en-US", { timeZone: tz, timeZoneName: "longOffset" })));
  const name = f.formatToParts(ms).find((p) => p.type === "timeZoneName")?.value ?? "";
  const m = /^GMT(?:([+\-−])(\d{1,2})(?::(\d{2}))?)?$/.exec(name);
  if (!m) throw new ToolError(`Cannot work out the offset of time zone ${tz}`);
  return m[1] ? (m[1] === "+" ? 1 : -1) * (Number(m[2]) * 60 + Number(m[3] ?? 0)) : 0;
}

/** The wall clock reading YYYY-MM-DDTHH:mm:ss of an instant at a fixed offset. */
function wall(ms: number, offset: number): string {
  const d = new Date(ms + offset * 60_000);
  return `${pad(d.getUTCFullYear(), 4)}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}T${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
}

/** ISO 8601 date-time with offset. */
function iso(ms: number, offset: number): string {
  if (offset === 0) return `${wall(ms, 0)}Z`;
  return `${wall(ms, offset)}${offset < 0 ? "-" : "+"}${pad(Math.floor(Math.abs(offset) / 60))}:${pad(Math.abs(offset) % 60)}`;
}

/** Offset written at the end of an ISO 8601 date-time, in minutes. */
function offsetOf(s: string): number {
  const m = /([+-])(\d{2}):?(\d{2})$/.exec(s);
  return m ? (m[1] === "-" ? -1 : 1) * (Number(m[2]) * 60 + Number(m[3])) : 0;
}

/** Instant for a wall clock reading in a zone. Run twice so a reading just after a clock change still lands on the right offset. */
function fromWall(w: string, tz: string): number {
  const asUtc = Date.parse(`${w.slice(0, 19)}Z`);
  return asUtc - zoneOffset(asUtc - zoneOffset(asUtc, tz) * 60_000, tz) * 60_000;
}

function instant(t: GTime): number {
  const ms = /^(utc|etc\/utc)$/i.test(t.timeZone) ? Date.parse(`${t.dateTime.slice(0, 19)}Z`) : validZone(t.timeZone) ? fromWall(t.dateTime, t.timeZone) : NaN;
  if (Number.isNaN(ms)) throw new ToolError(`Microsoft Graph returned an event time this server cannot read (${t.timeZone})`);
  return ms;
}

/**
 * The calendar date of an all-day event's start or (exclusive) end. With a known zone this is the date there.
 * Otherwise the instant is local midnight at some offset, and offsets from +11:00 to +14:00 fall at or after 11:00 UTC the day before.
 * That is right for every zone in use except the few at -11:00 and +14:00, whose midnights share an hour with others.
 */
function allDayDate(ms: number, zone: string | null): string {
  if (zone) return wall(ms, zoneOffset(ms, zone)).slice(0, 10);
  const d = new Date(ms);
  const nextDay = d.getUTCHours() * 60 + d.getUTCMinutes() >= 11 * 60;
  return new Date(ms + (nextDay ? 86_400_000 : 0)).toISOString().slice(0, 10);
}

/** Graph's start or end for a request. Timed input is rewritten as the wall clock in `tz`, so the offset typed by the caller is honoured. */
function graphTime(value: string, tz: string | undefined): GTime {
  if (!value.includes("T")) return { dateTime: `${value}T00:00:00`, timeZone: tz ?? "UTC" };
  const ms = Date.parse(value);
  return { dateTime: wall(ms, tz ? zoneOffset(ms, tz) : 0), timeZone: tz ?? "UTC" };
}

// ---- Event shape ----

const DAYS: Record<string, string> = { sunday: "SU", monday: "MO", tuesday: "TU", wednesday: "WE", thursday: "TH", friday: "FR", saturday: "SA" };
const INDEXES: Record<string, number> = { first: 1, second: 2, third: 3, fourth: 4, last: -1 };
const RESPONSES: Record<string, "accepted" | "tentative" | "declined"> = { accepted: "accepted", organizer: "accepted", tentativelyAccepted: "tentative", declined: "declined" };

const FREQ: Record<string, string> = {
  daily: "DAILY",
  weekly: "WEEKLY",
  absoluteMonthly: "MONTHLY",
  relativeMonthly: "MONTHLY",
  absoluteYearly: "YEARLY",
  relativeYearly: "YEARLY",
};

/** Graph's repeat pattern as one RFC 5545 RRULE line, or null for a pattern this does not know. */
function rrule(r: GRecurrence): string[] | null {
  const p = r.pattern;
  const freq = FREQ[p?.type ?? ""];
  if (!p || !freq) return null;
  const days = (p.daysOfWeek ?? []).map((d) => DAYS[d.toLowerCase()]).filter(Boolean);
  const parts = [`FREQ=${freq}`, `INTERVAL=${p.interval ?? 1}`];
  if (p.type === "weekly") {
    if (days.length) parts.push(`BYDAY=${days.join(",")}`);
    const wkst = DAYS[(p.firstDayOfWeek ?? "").toLowerCase()];
    if (wkst) parts.push(`WKST=${wkst}`);
  } else if (p.type?.startsWith("absolute")) {
    if (p.type === "absoluteYearly" && p.month) parts.push(`BYMONTH=${p.month}`);
    if (p.dayOfMonth) parts.push(`BYMONTHDAY=${p.dayOfMonth}`);
  } else if (p.type?.startsWith("relative")) {
    if (!days.length || !(p.index && p.index in INDEXES)) return null;
    if (p.type === "relativeYearly" && p.month) parts.push(`BYMONTH=${p.month}`);
    parts.push(`BYDAY=${days.join(",")}`, `BYSETPOS=${INDEXES[p.index]}`);
  }
  if (r.range?.type === "endDate" && r.range.endDate) parts.push(`UNTIL=${r.range.endDate.replaceAll("-", "")}`);
  else if (r.range?.type === "numbered" && r.range.numberOfOccurrences) parts.push(`COUNT=${r.range.numberOfOccurrences}`);
  return [`RRULE:${parts.join(";")}`];
}

function person(a: GAddress | undefined): Person | null {
  const address = a?.emailAddress?.address?.trim();
  if (!address) return null;
  const name = a?.emailAddress?.name?.trim() ?? "";
  return { email: address, name: name && name.toLowerCase() !== address.toLowerCase() ? name : null };
}

function toEvent(g: GEvent, calendar: string): CalendarEvent {
  const zone = ianaZone(g.originalStartTimeZone);
  const s = instant(g.start);
  const e = instant(g.end);
  const allDay = g.isAllDay === true;
  const at = (ms: number) => (allDay ? allDayDate(ms, zone) : iso(ms, zone ? zoneOffset(ms, zone) : 0));
  return {
    id: g.id,
    calendar,
    occurrence: {
      series_id: g.seriesMasterId ?? null,
      original_start: originalSlot(g.originalStart),
      original_timezone: g.originalStartTimeZone ?? null,
      kind: g.type === "singleInstance" ? "single" : g.type === "occurrence" ? "occurrence" : g.type === "exception" ? "exception" : g.type === "seriesMaster" ? "series" : "unknown",
      status: g.isCancelled === true ? "cancelled" : g.isCancelled === false ? "active" : "unknown",
      revision: g.changeKey ?? null,
    },
    title: g.subject ?? "",
    start: at(s),
    end: at(e),
    timezone: zone,
    all_day: allDay,
    location: g.location?.displayName?.trim() || null,
    description: g.body?.content?.trim() || g.bodyPreview?.trim() || null,
    attendees: (g.attendees ?? []).flatMap((a) => {
      const p = person(a);
      return p ? [{ ...p, response: RESPONSES[a.status?.response ?? ""] ?? ("needs_action" as const) }] : [];
    }),
    organiser: person(g.organizer),
    recurrence: g.recurrence ? rrule(g.recurrence) : null,
    link: g.webLink ?? null,
  };
}

// ---- Requests ----

const eventPath = (calendarId: string | undefined, id: string) => (calendarId ? `calendars/${enc(calendarId)}/events/${enc(id)}` : `events/${enc(id)}`);
const viewPath = (calendarId: string | undefined) => (calendarId ? `calendars/${enc(calendarId)}/calendarView` : "calendar/calendarView");

// At most `maxPages` calls, and never more than 2 (100 calendars). `more` says there are calendars past what was read.
async function calendars(g: GraphClient, maxPages: number): Promise<{ items: CalendarInfo[]; more: boolean; calls: number }> {
  const { items, more, calls } = await pages<GCalendar>(g, "calendars", { $select: "id,name,isDefaultCalendar,canEdit", $top: 50 }, { max: Math.min(2, maxPages) });
  return { items: items.map((c) => ({ id: c.id, name: c.name ?? "", primary: c.isDefaultCalendar === true, can_edit: c.canEdit === true, timezone: null })), more, calls };
}

const budgetOf = (ctx: ToolCtx) => Math.max(2, ctx.callBudget ?? Infinity);

async function fetchEvent(g: GraphClient, calendarId: string | undefined, id: string): Promise<CalendarEvent> {
  const raw = await g
    .request<GEvent>("GET", eventPath(calendarId, id), { query: calendarId ? {} : { $expand: "calendar($select=id)" }, textBody: true })
    .catch(missing("Event"));
  const ev = toEvent(raw, calendarId ?? raw.calendar?.id ?? "");
  // An occurrence of a repeating event carries no repeat rule of its own; it is on the series.
  if (!raw.recurrence && raw.seriesMasterId && (raw.type === "occurrence" || raw.type === "exception")) {
    const master = await g.request<GEvent>("GET", `events/${enc(raw.seriesMasterId)}`, { query: { $select: "recurrence" } }).catch(missing("Series"));
    ev.recurrence = master.recurrence ? rrule(master.recurrence) : null;
  }
  return ev;
}

async function listEvents(ctx: ToolCtx, a: ListEventsArgs): Promise<{ events: CalendarEvent[]; skipped?: Skipped }> {
  const g = graph(ctx);
  let left = budgetOf(ctx);
  let targets: { id: string }[] = a.calendar_id ? [{ id: a.calendar_id }] : [];
  let notRead = 0;
  let moreCalendars = false;
  if (!a.calendar_id) {
    // One call is kept back so at least the main calendar's events are read.
    const list = await calendars(g, left - 1);
    left -= list.calls;
    const sorted = list.items.sort((x, y) => Number(y.primary) - Number(x.primary));
    targets = sorted.slice(0, Math.min(MAX_CALENDARS, left));
    notRead = sorted.length - targets.length;
    moreCalendars = list.more;
  }
  // The calls left are shared out evenly, the spare ones to the first calendars, so the main calendar is read furthest.
  const pagesFor = (i: number) => Math.min(MAX_PAGES, Math.floor(left / targets.length) + (i < left % targets.length ? 1 : 0));
  const needle = a.query?.toLowerCase();
  const matches = (x: GEvent) =>
    x.isCancelled !== true && (!needle || [x.subject, x.location?.displayName, x.bodyPreview].some((t) => t?.toLowerCase().includes(needle)));
  const perCalendar = await Promise.all(
    targets.map(async (c, i) => {
      // Graph cannot search a calendar view, so a query is applied here and may need several pages. One more than
      // max_results is enough: the row uses the extra one to say there is more.
      const want = a.max_results + 1;
      const { items, more } = await pages<GEvent>(
        g,
        viewPath(c.id),
        { startDateTime: a.start, endDateTime: a.end, $orderby: "start/dateTime", $select: LIST_FIELDS, $top: needle ? PAGE_SIZE : Math.min(PAGE_SIZE, want) },
        { max: pagesFor(i), want, accept: matches },
      ).catch(missing("Calendar"));
      return { events: items.map((x) => toEvent(x, c.id)), cutShort: more && items.length < want };
    }),
  );
  const cutShort = perCalendar.filter((x) => x.cutShort).length;
  const events = perCalendar.flatMap((x) => x.events);
  if (!notRead && !moreCalendars && !cutShort) return { events };
  return { events, skipped: { calendars: notRead, ...(moreCalendars && { more_calendars: true }), ...(cutShort && { cut_short: cutShort }) } };
}

async function findFreeTime(ctx: ToolCtx, a: FindFreeTimeArgs): Promise<TimeRange[]> {
  const g = graph(ctx);
  const from = Date.parse(a.start);
  const to = Date.parse(a.end);
  // All calendars share the same request allowance. A partial view cannot establish availability.
  const budget = { remaining: budgetOf(ctx) };
  const lists = await Promise.all(
    [...new Set(a.calendar_ids ?? [undefined])].map(async (id) => {
      const { items, more } = await pages<GEvent>(
        g,
        viewPath(id),
        { startDateTime: a.start, endDateTime: a.end, $select: BUSY_FIELDS, $top: PAGE_SIZE },
        { max: MAX_PAGES, budget },
      ).catch(missing("Calendar"));
      if (more) throw new ToolError("There are too many events in that range to work out free time. Use a shorter range.");
      return items;
    }),
  );
  // Free, working-elsewhere and declined events leave the time open, as do cancelled ones.
  const busy = lists
    .flat()
    .filter((x) => x.isCancelled !== true && x.responseStatus?.response !== "declined" && x.showAs !== "free" && x.showAs !== "workingElsewhere")
    .map((x): [number, number] => [Math.max(from, instant(x.start)), Math.min(to, instant(x.end))])
    .filter(([s, e]) => e > s)
    .sort((x, y) => x[0] - y[0]);
  const free: TimeRange[] = [];
  const offset = offsetOf(a.start);
  const need = a.duration_minutes * 60_000;
  let cursor = from;
  for (const [s, e] of [...busy, [to, to] as [number, number]]) {
    if (s - cursor >= need) free.push({ start: iso(cursor, offset), end: iso(s, offset) });
    cursor = Math.max(cursor, e);
  }
  return free;
}

function times(a: { start: string; end: string; timezone?: string }) {
  return { isAllDay: !a.start.includes("T"), start: graphTime(a.start, a.timezone), end: graphTime(a.end, a.timezone) };
}

const attendeeList = (list: string[]) => list.map((s) => ({ ...recipient(s), type: "required" }));

export const outlookCalendar: CalendarApi = {
  async listCalendars(ctx) {
    const { items, more } = await calendars(graph(ctx), budgetOf(ctx));
    return more ? { calendars: items, skipped: { calendars: 0, more_calendars: true } } : { calendars: items };
  },
  listEvents,
  getEvent: async (ctx, a) => fetchEvent(graph(ctx), a.calendar_id, a.event_id),
  findFreeTime,

  async createEvent(ctx: ToolCtx, a: CreateEventArgs) {
    const g = graph(ctx);
    const body = {
      subject: a.title,
      ...times(a),
      ...(a.location !== undefined && { location: { displayName: a.location } }),
      ...(a.description !== undefined && { body: { contentType: "text", content: a.description } }),
      ...(a.attendees?.length ? { attendees: attendeeList(a.attendees) } : {}),
    };
    const made = await g.request<GEvent>("POST", a.calendar_id ? `calendars/${enc(a.calendar_id)}/events` : "events", { body }).catch(missing("Calendar"));
    return fetchEvent(g, a.calendar_id, made.id);
  },

  async updateEvent(ctx: ToolCtx, a: UpdateEventArgs) {
    const g = graph(ctx);
    // Graph keeps the zone with the start and end, so a zone cannot change on its own.
    if (a.timezone !== undefined && a.start === undefined) throw new ToolError("timezone can only change together with start and end");
    const body = {
      ...(a.title !== undefined && { subject: a.title }),
      ...(a.start !== undefined && a.end !== undefined && times({ start: a.start, end: a.end, timezone: a.timezone })),
      ...(a.location !== undefined && { location: { displayName: a.location } }),
      ...(a.description !== undefined && { body: { contentType: "text", content: a.description } }),
      ...(a.attendees !== undefined && { attendees: attendeeList(a.attendees) }),
    };
    await g.request("PATCH", eventPath(a.calendar_id, a.event_id), { body }).catch(missing("Event"));
    return fetchEvent(g, a.calendar_id, a.event_id);
  },

  async deleteEvent(ctx, a) {
    await graph(ctx).request("DELETE", eventPath(a.calendar_id, a.event_id)).catch(missing("Event"));
  },

  async respondEvent(ctx, a) {
    const action = { accept: "accept", tentative: "tentativelyAccept", decline: "decline" }[a.response];
    await graph(ctx)
      .request("POST", `${eventPath(a.calendar_id, a.event_id)}/${action}`, { body: { sendResponse: true, ...(a.comment !== undefined && { comment: a.comment }) } })
      .catch(missing("Event"));
  },
};
