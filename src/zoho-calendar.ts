import type { CalendarApi, CalendarEvent, CalendarInfo, ListEventsArgs, Skipped } from "./calendar-tools";
import type { ToolCtx } from "./tools";
import { bareAddress, ToolError } from "./tool-common";
import { ZohoError } from "./zoho-client";
import { originalSlot } from "./calendar-occurrence";

type ZCalendar = { uid: string; name?: string; isdefault?: boolean; privilege?: string; timezone?: string };
type ZEvent = {
  uid: string; etag?: string | number; estatus?: string; title?: string; isallday?: boolean; dateandtime?: { start?: string; end?: string; timezone?: string };
  location?: string; description?: string; organizer?: string; rrule?: string; recurrenceid?: string; repeat?: unknown;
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
    if (e instanceof ZohoError) throw new ToolError(`Zoho Calendar could not read that resource (status ${e.status})`, { cause: e });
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

/** A range with no events comes back as one entry holding only a message. */
const noEvents = (items: ZEvent[]) => items.length === 1 && Object.keys(items[0]).join() === "message"
  && (items[0] as { message?: unknown }).message === "No events found.";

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
  if (Date.parse(end) < Date.parse(start)) throw new ToolError("Zoho Calendar returned an invalid event time");
  if (e.attendees !== undefined && !Array.isArray(e.attendees)) throw new ToolError("Zoho Calendar returned invalid attendees");
  let slot: string | null = null;
  if (typeof e.recurrenceid === "string" && e.recurrenceid) {
    try { slot = iso(e.recurrenceid, e.isallday); }
    catch { /* An unknown recurrence tag must not invalidate an otherwise readable event. */ }
  }
  const responses: Record<string, "accepted" | "tentative" | "declined" | "needs_action"> = { ACCEPTED: "accepted", TENTATIVE: "tentative", DECLINED: "declined" };
  return {
    id: e.uid, calendar, title: typeof e.title === "string" ? e.title : "", start,
    // An all-day end is exclusive, so a day that ends on its own date covers that day.
    end: e.isallday && end === start ? new Date(Date.parse(end) + 86400000).toISOString().slice(0, 10) : end,
    occurrence: {
      series_id: slot ? e.uid : null,
      original_start: slot ? originalSlot(slot) : null,
      original_timezone: slot && !e.isallday ? (slot.endsWith("Z") ? "UTC" : slot.slice(-6)) : null,
      kind: slot ? "occurrence" : e.rrule && !e.recurrenceid ? "series" : "unknown",
      status: e.estatus === "deleted" || e.estatus === "cancelled" ? "cancelled" : "unknown",
      revision: typeof e.etag === "string" || typeof e.etag === "number" ? String(e.etag) : null,
    },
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
const writeTime = (s: string) => {
  if (!s.includes("T")) return s.replace(/-/g, "");
  const ms = Date.parse(s);
  if (ms % 1000 !== 0) throw new ToolError("Zoho Calendar only accepts times to the nearest second");
  return compact(ms);
};
const budget = (ctx: ToolCtx) => Math.max(0, Math.min(50, ctx.callBudget ?? 50));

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
  if (!item.all_day) {
    const start = Date.parse(item.start);
    return start < to && (Date.parse(item.end) > from || start === from);
  }
  if (!item.timezone) throw new ToolError("Zoho Calendar returned an all-day event without a time zone");
  return localMidnight(item.end, item.timezone, cache) > from && localMidnight(item.start, item.timezone, cache) < to;
}

/**
 * The stored event, for a change to it. Every occurrence of a repeating event has the id of the series, and Zoho applies a change
 * that names no occurrence to all of them, so a repeating event is refused here.
 */
async function oneOffEvent(ctx: ToolCtx, path: string, id: string): Promise<ZEvent> {
  const items = list<ZEvent>(await call(ctx, path), "events");
  if (items.some((e) => e.uid !== id)) throw new ToolError("Zoho Calendar returned a different event");
  if (items.length > 1 || items.some((e) => e.rrule || e.recurrenceid || (e.repeat && Object.keys(e.repeat).length)))
    throw new ToolError("This event repeats, and Postie cannot change one occurrence of it in Zoho. Nothing was changed. Use Zoho Calendar for this event.");
  if (!items.length) throw new ToolError("Zoho Calendar did not return that event");
  return items[0];
}

export const zohoCalendar: CalendarApi = {
  async listCalendars(ctx) {
    const items = await calendars(ctx);
    return { calendars: items.map((c): CalendarInfo => ({ id: c.uid, name: c.name ?? c.uid, primary: !!c.isdefault, can_edit: ["owner", "edit", "delegate"].includes(c.privilege?.toLowerCase() ?? ""), timezone: c.timezone ?? null })) };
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
    // An event can come back in more than one part of the range.
    const unreadable = new Set<string>();
    const from = Date.parse(a.start), to = Date.parse(a.end);
    for (const id of ids) {
      if (!remaining) { skippedCalendars++; continue; }
      let cursor = from;
      while (cursor < to && remaining > 0) {
        const end = Math.min(to, cursor + 30 * 86400000);
        const body = await call(ctx, eventsPath(id), { range: JSON.stringify({ start: compact(Math.floor(cursor / 1000) * 1000), end: compact(Math.ceil(end / 1000) * 1000) }), byinstance: true });
        remaining--;
        if (body.has_more || body.hasMore || body.next_page || body.nextPageToken || body.truncated) {
          throw new ToolError("Zoho Calendar returned an incomplete range. Choose a smaller window.");
        }
        const found = list<ZEvent>(body, "events");
        for (const raw of noEvents(found) ? [] : found) {
          let item: CalendarEvent;
          try {
            item = event(raw, id, zones.get(id));
            if (!overlaps(item, from, to, dateCache)) continue;
          } catch (e) {
            if (!(e instanceof ToolError)) throw e;
            unreadable.add(JSON.stringify(raw));
            continue;
          }
          const startAt = (e: CalendarEvent) => e.all_day && e.timezone ? localMidnight(e.start, e.timezone, dateCache) : Date.parse(e.start);
          // Assign an event spanning multiple chunks to the first chunk it overlaps.
          if (!overlaps(item, cursor, end, dateCache) || (cursor > from && startAt(item) < cursor)) continue;
          if (a.query && !`${item.title} ${item.description ?? ""} ${item.location ?? ""}`.toLowerCase().includes(a.query.toLowerCase())) continue;
          if (item.occurrence?.original_start && events.some((e) => e.calendar === id && e.id === item.id && e.occurrence?.original_start === item.occurrence?.original_start)) continue;
          events.push(item);
          events.sort((x, y) => startAt(x) - startAt(y));
          if (events.length > a.max_results + 1) events.pop();
        }
        cursor = end;
      }
      if (cursor < to) cutShort++;
    }
    const skipped: Skipped = { calendars: skippedCalendars, ...(cutShort ? { cut_short: cutShort } : {}), ...(unreadable.size ? { unreadable: unreadable.size } : {}) };
    return { events, sortedByInstant: true, ...(skippedCalendars || cutShort || unreadable.size ? { skipped } : {}) };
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
  // Zoho listings can leave guests out, so every change counts as reaching others.
  involvesOthers: async () => true,
  async createEvent(ctx, a) {
    let id = a.calendar_id;
    if (!id) {
      const primary = (await calendars(ctx)).find((c) => c.isdefault);
      if (!primary) throw new ToolError("Zoho Calendar did not identify a main calendar");
      id = primary.uid;
    }
    if ((a.location?.length ?? 0) > 255) throw new ToolError("Zoho Calendar locations can be at most 255 characters");
    const attendees = a.attendees?.map((item) => {
      const email = bareAddress(item);
      if (!/^[^\s@<>,;]+@[^\s@<>,;]+$/.test(email)) throw new ToolError("Not a valid attendee address");
      return { email };
    });
    const data = {
      title: a.title,
      dateandtime: { start: writeTime(a.start), end: writeTime(a.end), ...(a.timezone ? { timezone: a.timezone } : {}) },
      isallday: !a.start.includes("T"),
      ...(a.location !== undefined ? { location: a.location } : {}),
      ...(a.description !== undefined ? { description: a.description } : {}),
      ...(attendees !== undefined ? { attendees } : {}),
    };
    const body = await client(ctx).request<Record<string, unknown>>("calendar", "POST", eventsPath(id), { query: { eventdata: JSON.stringify(data) }, once: true });
    try {
      const items = list<ZEvent>(body, "events");
      if (items.length !== 1) throw new Error();
      return event(items[0], id, a.timezone);
    } catch { throw new ToolError("Zoho Calendar did not confirm one event. Check the calendar before trying again."); }
  },
  async findFreeTime(ctx, a) {
    if (a.calendar_ids) throw new ToolError("Zoho free/busy checks all calendars and cannot filter calendar ids");
    const from = Date.parse(a.start), to = Date.parse(a.end);
    // The documented request has no offset. Widen it so the requested instants remain covered in any civil time zone.
    const body = await call(ctx, "/calendars/freebusy", { uemail: ctx.email, sdate: compact(from - 2 * 86400000).slice(0, -1), edate: compact(to + 2 * 86400000).slice(0, -1), ftype: "eventbased" });
    const intervals = list<{ startTime?: unknown; endTime?: unknown; fbtype?: unknown }>(body, "freebusy").map((item) => {
      if (typeof item.fbtype !== "string") throw new ToolError("Zoho returned an invalid free/busy interval");
      const start = Date.parse(iso(item.startTime, false)), end = Date.parse(iso(item.endTime, false));
      if (end < start) throw new ToolError("Zoho returned an invalid free/busy interval");
      return { start, end, type: item.fbtype.toLowerCase() };
    }).filter((item) => item.type !== "free").sort((a, b) => a.start - b.start);
    const free: { start: string; end: string }[] = [];
    let cursor = from;
    for (const item of intervals) {
      const start = Math.max(from, item.start), end = Math.min(to, item.end);
      if (end <= start) continue;
      if (start - cursor >= a.duration_minutes * 60000) free.push({ start: new Date(cursor).toISOString(), end: new Date(start).toISOString() });
      cursor = Math.max(cursor, end);
    }
    if (to - cursor >= a.duration_minutes * 60000) free.push({ start: new Date(cursor).toISOString(), end: new Date(to).toISOString() });
    return free;
  },
  async updateEvent(ctx, a) {
    if (a.attendees !== undefined) throw new ToolError("Zoho cannot safely replace attendees with this tool");
    if (a.timezone && !a.start) throw new ToolError("For Zoho, give start and end when changing the time zone");
    if ((a.location?.length ?? 0) > 255) throw new ToolError("Zoho Calendar locations can be at most 255 characters");
    let id = a.calendar_id;
    if (!id) {
      const primary = (await calendars(ctx)).find((c) => c.isdefault);
      if (!primary) throw new ToolError("Zoho Calendar did not identify a main calendar");
      id = primary.uid;
    }
    const path = `${eventsPath(id)}/${eventSegment(a.event_id)}`;
    const current = await oneOffEvent(ctx, path, a.event_id);
    const timezone = a.timezone ?? current.dateandtime?.timezone;
    const data = {
      ...(a.title !== undefined ? { title: a.title } : {}),
      ...(a.start && a.end ? { dateandtime: { start: writeTime(a.start), end: writeTime(a.end), ...(timezone ? { timezone } : {}) }, isallday: !a.start.includes("T") } : {}),
      ...(a.location !== undefined ? { location: a.location } : {}),
      ...(a.description !== undefined ? { description: a.description } : {}),
    };
    const body = await client(ctx).request<Record<string, unknown>>("calendar", "PATCH", path, { query: { eventdata: JSON.stringify(data) }, once: true });
    try {
      const items = list<ZEvent>(body, "events");
      if (items.length !== 1 || items[0].uid !== a.event_id) throw new Error();
      return event(items[0], id, timezone);
    } catch { throw new ToolError("Zoho Calendar did not confirm the change. Check the event before trying again."); }
  },
  async deleteEvent(ctx, a) {
    let id = a.calendar_id;
    if (!id) {
      const primary = (await calendars(ctx)).find((c) => c.isdefault);
      if (!primary) throw new ToolError("Zoho Calendar did not identify a main calendar");
      id = primary.uid;
    }
    const path = `${eventsPath(id)}/${eventSegment(a.event_id)}`;
    const current = await oneOffEvent(ctx, path, a.event_id);
    if (!/^\d+$/.test(String(current.etag ?? ""))) throw new ToolError("Zoho Calendar did not return the current event version");
    const response = await client(ctx).request<Record<string, unknown>>("calendar", "DELETE", path, { query: { eventdata: JSON.stringify({ uid: a.event_id, etag: String(current.etag) }) }, once: true });
    const deleted = list<ZEvent>(response, "events");
    if (deleted.length !== 1 || deleted[0].uid !== a.event_id || deleted[0].estatus !== "deleted") throw new ToolError("Zoho Calendar did not confirm deletion. Check the event before trying again.");
  },
  async respondEvent(ctx, a) {
    if (a.comment !== undefined) throw new ToolError("Zoho Calendar does not support a note with this invitation response");
    let id = a.calendar_id;
    if (!id) {
      const primary = (await calendars(ctx)).find((c) => c.isdefault);
      if (!primary) throw new ToolError("Zoho Calendar did not identify a main calendar");
      id = primary.uid;
    }
    const actions = { accept: "accept", decline: "decline", tentative: "tentativelyAccept" } as const;
    const statuses = { accept: "ACCEPTED", decline: "DECLINED", tentative: "TENTATIVE" } as const;
    const path = `${eventsPath(id)}/${eventSegment(a.event_id)}`;
    await oneOffEvent(ctx, path, a.event_id);
    const result = await client(ctx).request<{ uid?: unknown; status?: unknown; attendees?: unknown }>("calendar-v2", "POST", `${path}/${actions[a.response]}`, { once: true });
    if (!result || result.status !== "success" || result.uid !== a.event_id || !Array.isArray(result.attendees) ||
        !result.attendees.some((attendee) => typeof attendee?.email === "string" && attendee.email.toLowerCase() === ctx.email.toLowerCase() && attendee.status === statuses[a.response])) {
      throw new ToolError("Zoho Calendar did not confirm the invitation response. Check the event before trying again.");
    }
  },
};
