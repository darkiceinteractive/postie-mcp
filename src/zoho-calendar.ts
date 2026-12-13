import type { CalendarApi, CalendarEvent, CalendarInfo, ListEventsArgs, Skipped } from "./calendar-tools";
import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { ZohoError } from "./zoho-client";

type ZCalendar = { uid: string; name?: string; isdefault?: boolean; privilege?: string; timezone?: string };
type ZEvent = {
  uid: string; title?: string; isallday?: boolean; dateandtime?: { start?: string; end?: string; timezone?: string };
  location?: string; description?: string; organizer?: string; rrule?: string;
  attendees?: { email?: string; status?: string }[];
};

function client(ctx: ToolCtx) {
  if (!ctx.zoho) throw new ToolError("Zoho Calendar is not available for this account");
  return ctx.zoho;
}

async function call(ctx: ToolCtx, path: string, query?: Record<string, string | boolean>) {
  try {
    return await client(ctx).request<Record<string, unknown>>("calendar", "GET", path, { query, retryOnThrottle: false });
  } catch (e) {
    if (e instanceof ZohoError) throw new ToolError(`Zoho Calendar could not read that resource (status ${e.status})`);
    throw e;
  }
}

function list<T>(body: Record<string, unknown>, key: string): T[] {
  const value = body[key];
  if (!Array.isArray(value) || value.length > 5000 || value.some((item) => !item || typeof item !== "object" || Array.isArray(item))) {
    throw new ToolError("Zoho Calendar returned an invalid response");
  }
  return value as T[];
}

async function calendars(ctx: ToolCtx): Promise<ZCalendar[]> {
  const items = list<ZCalendar>(await call(ctx, "/calendars", { category: "all", showhiddencal: true }), "calendars");
  if (items.some((c) => typeof c.uid !== "string" || !/^(?!\.{1,2}$)[A-Za-z0-9_=+/@.#-]{1,512}$/.test(c.uid))) throw new ToolError("Zoho Calendar returned an invalid calendar");
  return items.sort((a, b) => Number(Boolean(b.isdefault)) - Number(Boolean(a.isdefault)));
}

function iso(value: unknown, allDay: boolean): string {
  if (typeof value !== "string") throw new ToolError("Zoho Calendar returned an invalid event time");
  if (allDay) {
    const m = /^(\d{4})(\d{2})(\d{2})$/.exec(value);
    if (m) {
      const result = `${m[1]}-${m[2]}-${m[3]}`;
      if (Number.isFinite(Date.parse(result)) && new Date(result).toISOString().startsWith(result)) return result;
    }
  } else {
    const m = /^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})(Z|[+-]\d{4})$/.exec(value);
    if (m) {
      const offset = m[7] === "Z" ? "Z" : `${m[7].slice(0, 3)}:${m[7].slice(3)}`;
      const result = `${m[1]}-${m[2]}-${m[3]}T${m[4]}:${m[5]}:${m[6]}${offset}`;
      const date = `${m[1]}-${m[2]}-${m[3]}`;
      if (Number.isFinite(Date.parse(result)) && new Date(`${date}T00:00:00Z`).toISOString().startsWith(date)
        && Number(m[4]) < 24 && Number(m[5]) < 60 && Number(m[6]) < 60
        && (m[7] === "Z" || (Number(m[7].slice(1, 3)) < 24 && Number(m[7].slice(3)) < 60))) return result;
    }
  }
  throw new ToolError("Zoho Calendar returned an invalid event time");
}

function event(e: ZEvent, calendar: string, calendarTimezone?: string): CalendarEvent {
  if (typeof e.uid !== "string" || !/^(?!\.{1,2}$)[A-Za-z0-9_=+/@.\-]{1,1024}$/.test(e.uid) || typeof e.isallday !== "boolean" || !e.dateandtime || typeof e.dateandtime !== "object") throw new ToolError("Zoho Calendar returned an invalid event");
  const start = iso(e.dateandtime.start, e.isallday);
  const end = iso(e.dateandtime.end, e.isallday);
  if (!(Date.parse(end) > Date.parse(start))) throw new ToolError("Zoho Calendar returned an invalid event time");
  if (e.attendees !== undefined && !Array.isArray(e.attendees)) throw new ToolError("Zoho Calendar returned invalid attendees");
  const responses: Record<string, "accepted" | "tentative" | "declined" | "needs_action"> = { ACCEPTED: "accepted", TENTATIVE: "tentative", DECLINED: "declined" };
  return {
    id: e.uid, calendar, title: typeof e.title === "string" ? e.title : "", start, end,
    timezone: typeof e.dateandtime.timezone === "string" && e.dateandtime.timezone ? e.dateandtime.timezone : calendarTimezone ?? null, all_day: e.isallday,
    location: typeof e.location === "string" ? e.location : null,
    description: typeof e.description === "string" ? e.description : null,
    attendees: (e.attendees ?? []).flatMap((a) => a && typeof a.email === "string" ? [{ email: a.email, name: null, response: responses[a.status ?? ""] ?? "needs_action" }] : []),
    organiser: typeof e.organizer === "string" && e.organizer ? { email: e.organizer, name: null } : null,
    recurrence: typeof e.rrule === "string" && e.rrule ? [`RRULE:${e.rrule}`] : null, link: null,
  };
}

const calendarSegment = (id: string) => {
  if (typeof id !== "string" || !/^(?!\.{1,2}$)[A-Za-z0-9_=+/@.#-]{1,512}$/.test(id)) throw new ToolError("Not a valid calendar id");
  return encodeURIComponent(id);
};
const eventSegment = (id: string) => {
  if (typeof id !== "string" || !/^(?!\.{1,2}$)[A-Za-z0-9_=+/@.\-]{1,1024}$/.test(id)) throw new ToolError("Not a valid event id");
  return encodeURIComponent(id);
};
const eventsPath = (id: string) => `/calendars/${calendarSegment(id)}/events`;
const compact = (ms: number) => new Date(ms).toISOString().replace(/[-:]/g, "").replace(/\.\d{3}Z$/, "Z");
const budget = (ctx: ToolCtx) => Math.max(0, Math.min(50, ctx.callBudget ?? 50));
const unsupported = async (): Promise<never> => { throw new ToolError("This operation is not available for Zoho Calendar"); };

// Resolve the start of a local date, including a transition that skips midnight.
function localMidnight(date: string, timezone: string, cache: Map<string, number>): number {
  const key = JSON.stringify([date, timezone]);
  const cached = cache.get(key);
  if (cached !== undefined) return cached;
  const target = Date.parse(`${date}T00:00:00Z`);
  let format: Intl.DateTimeFormat;
  try {
    format = new Intl.DateTimeFormat("en-CA", { timeZone: timezone, year: "numeric", month: "2-digit", day: "2-digit" });
  } catch {
    throw new ToolError("Zoho Calendar returned an invalid event time zone");
  }
  const dateAt = (ms: number) => {
    const p = Object.fromEntries(format.formatToParts(ms).filter((part) => part.type !== "literal").map((part) => [part.type, part.value]));
    return `${p.year}-${p.month}-${p.day}`;
  };
  let low = target - 36 * 3600000;
  let high = target + 36 * 3600000;
  if (dateAt(low) >= date || dateAt(high) < date) throw new ToolError("Zoho Calendar returned an all-day event whose date cannot be resolved");
  while (high - low > 1) {
    const mid = Math.floor((low + high) / 2);
    if (dateAt(mid) < date) low = mid;
    else high = mid;
  }
  if (dateAt(high) !== date) throw new ToolError("Zoho Calendar returned an all-day event on a skipped date");
  cache.set(key, high);
  return high;
}

function overlaps(item: CalendarEvent, from: number, to: number, cache: Map<string, number>): boolean {
  if (!item.all_day) return Date.parse(item.end) > from && Date.parse(item.start) < to;
  if (!item.timezone) throw new ToolError("Zoho Calendar returned an all-day event without a time zone");
  return localMidnight(item.end, item.timezone, cache) > from && localMidnight(item.start, item.timezone, cache) < to;
}

export const zohoCalendar: CalendarApi = {
  async listCalendars(ctx) {
    const items = await calendars(ctx);
    return { calendars: items.map((c): CalendarInfo => ({ id: c.uid, name: c.name ?? c.uid, primary: !!c.isdefault, can_edit: false, timezone: c.timezone ?? null })) };
  },
  async listEvents(ctx, a: ListEventsArgs) {
    let remaining = budget(ctx);
    let ids: string[];
    const zones = new Map<string, string>();
    if (a.calendar_id) ids = [a.calendar_id];
    else {
      if (!remaining) throw new ToolError("Not enough requests available to list calendars");
      const found = await calendars(ctx);
      ids = found.map((c) => c.uid);
      for (const c of found) if (typeof c.timezone === "string" && c.timezone) zones.set(c.uid, c.timezone);
      remaining--;
    }
    const events: CalendarEvent[] = [];
    const dateCache = new Map<string, number>();
    let skippedCalendars = 0;
    let cutShort = 0;
    const from = Date.parse(a.start), to = Date.parse(a.end);
    for (const id of ids) {
      if (!remaining) { skippedCalendars++; continue; }
      let cursor = from;
      while (cursor < to && remaining > 0) {
        const end = Math.min(to, cursor + 30 * 86400000);
        const body = await call(ctx, eventsPath(id), { range: JSON.stringify({ start: compact(Math.floor(cursor / 1000) * 1000), end: compact(Math.ceil(end / 1000) * 1000) }), byinstance: true });
        remaining--;
        for (const raw of list<ZEvent>(body, "events")) {
          const item = event(raw, id, zones.get(id));
          if (!overlaps(item, from, to, dateCache)) continue;
          if (a.query && !`${item.title} ${item.description ?? ""} ${item.location ?? ""}`.toLowerCase().includes(a.query.toLowerCase())) continue;
          if (events.some((e) => e.calendar === id && e.id === item.id && e.start === item.start)) continue;
          events.push(item);
          const startAt = (e: CalendarEvent) => e.all_day && e.timezone ? localMidnight(e.start, e.timezone, dateCache) : Date.parse(e.start);
          events.sort((x, y) => startAt(x) - startAt(y));
          if (events.length > a.max_results + 1) events.pop();
        }
        cursor = end;
      }
      if (cursor < to) cutShort++;
    }
    const skipped: Skipped = { calendars: skippedCalendars, ...(cutShort ? { cut_short: cutShort } : {}) };
    return { events, sortedByInstant: true, ...(skippedCalendars || cutShort ? { skipped } : {}) };
  },
  async getEvent(ctx, a) {
    let id = a.calendar_id;
    let timezone: string | undefined;
    if (!id) {
      const primary = (await calendars(ctx)).find((c) => c.isdefault);
      if (!primary) throw new ToolError("Zoho Calendar did not identify a main calendar");
      id = primary.uid;
      timezone = primary.timezone;
    }
    const items = list<ZEvent>(await call(ctx, `${eventsPath(id)}/${eventSegment(a.event_id)}`), "events");
    if (items.length !== 1) throw new ToolError("Zoho Calendar did not return one event");
    if (items[0].uid !== a.event_id) throw new ToolError("Zoho Calendar returned a different event");
    return event(items[0], id, timezone);
  },
  findFreeTime: unsupported, createEvent: unsupported, updateEvent: unsupported, deleteEvent: unsupported, respondEvent: unsupported,
};
