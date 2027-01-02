// The calendar tools: one set of rows, inputs and one event shape for Google Calendar and Outlook calendar.
// The calendar area registers these rows, so hub.ts gates each like a mail row: account status, group switch, then scope.
// Each provider implements CalendarApi. The rows add the account, wrap event descriptions with untrusted(), sort and cap lists,
// so every provider returns the same shape.
// Only `import type` from tools.ts to avoid a value import cycle through the area registry.

import { z } from "zod";
import { freeRanges, googleCalendar } from "./google-calendar";
import { outlookCalendar } from "./outlook-calendar";
import { recipient } from "./outlook-tools";
import { zohoCalendar } from "./zoho-calendar";
import type { Provider, ToolCtx, ToolDef } from "./tools";
import { bareAddress, listFromString, mailboxes, stringList, ToolError, untrusted } from "./tool-common";

/** Google Calendar OAuth scopes. Read tools need `read`; tools that change events need `events`. */
export const CALENDAR_SCOPES = {
  read: "https://www.googleapis.com/auth/calendar.readonly",
  events: "https://www.googleapis.com/auth/calendar.events",
} as const;

/** Microsoft Graph calendar permissions, matched as the mail ones are. */
export const MS_CALENDAR_SCOPES = {
  read: "Calendars.Read",
  readWrite: "Calendars.ReadWrite",
} as const;
export const ZOHO_CALENDAR_SCOPES = { calendar: "ZohoCalendar.calendar.READ", events: "ZohoCalendar.event.READ", create: "ZohoCalendar.event.CREATE", update: "ZohoCalendar.event.UPDATE", delete: "ZohoCalendar.event.DELETE", freebusy: "ZohoCalendar.freebusy.READ" } as const;

export interface Person {
  email: string;
  name: string | null;
}

export interface Attendee extends Person {
  response: "accepted" | "tentative" | "declined" | "needs_action";
}

/**
 * The one event shape every provider returns.
 * Timed events: `start` and `end` are ISO 8601 date-times with an offset, and `timezone` is the IANA zone the event is kept in when known.
 * All-day events: `start` and `end` are dates (YYYY-MM-DD) and `end` is exclusive.
 * `description` is plain text from the provider; the rows wrap it with untrusted() before it leaves the server.
 * `recurrence` holds RFC 5545 lines (RRULE, EXDATE, RDATE) when the event repeats. `link` opens the event in the provider's calendar.
 */
export interface CalendarEvent {
  occurrence?: CalendarOccurrence;
  id: string;
  calendar: string;
  title: string;
  start: string;
  end: string;
  timezone: string | null;
  all_day: boolean;
  location: string | null;
  description: string | null;
  attendees: Attendee[];
  organiser: Person | null;
  recurrence: string[] | null;
  link: string | null;
}

export interface CalendarOccurrence {
  series_id: string | null;
  original_start: string | null;
  original_timezone: string | null;
  kind: "single" | "occurrence" | "exception" | "series" | "unknown";
  status: "active" | "cancelled" | "unknown";
  revision: string | null;
}

export interface CalendarInfo {
  id: string;
  name: string;
  primary: boolean;
  can_edit: boolean;
  timezone: string | null;
}

export interface TimeRange {
  start: string;
  end: string;
}

/**
 * What a list left out to stay within ctx.callBudget. `calendars`: calendars known but not read. `more_calendars`: the
 * calendar list itself was not read to its end. `cut_short`: calendars whose events were not all read.
 * `unreadable`: events left out because the provider's data for them made no sense, whatever the budget.
 */
export interface Skipped {
  calendars: number;
  more_calendars?: boolean;
  cut_short?: number;
  unreadable?: number;
}

const calendarsWere = (n: number) => `${n} ${n === 1 ? "calendar was" : "calendars were"}`;

function truncatedNote(s: Skipped, hint = ""): string {
  const notes: string[] = [];
  const parts: string[] = [];
  if (s.calendars > 0) parts.push(`${calendarsWere(s.calendars)} not read`);
  if (s.more_calendars) parts.push("the account has more calendars than were listed");
  if (s.cut_short) parts.push(`${calendarsWere(s.cut_short)} not read to the end`);
  const said = parts.join(", and ");
  if (said) notes.push(`${said[0].toUpperCase()}${said.slice(1)}, to stay within request limits.${hint}`);
  if (s.unreadable) notes.push(`${s.unreadable} ${s.unreadable === 1 ? "event was" : "events were"} left out because the provider returned details that could not be read. Check the calendar itself.`);
  return notes.join(" ");
}

const account = z.string().min(1).describe('Account alias or email address; "default" picks the default account');
// Google calendar ids look like addresses (team@group.calendar.google.com) and may hold "#", so dots are allowed here,
// but an id that is only "." or ".." is refused: those would change the path once the id is a path segment.
const calendarId = z
  .string()
  .regex(/^(?!\.{1,2}$)[A-Za-z0-9_=+/@.#-]{1,512}$/, "Not a valid calendar id")
  .describe("Calendar id from list_calendars");
const optionalCalendar = calendarId.optional().describe("Calendar id from list_calendars. Defaults to the account's main calendar.");
const eventId = z.string().regex(/^(?!\.{1,2}$)[A-Za-z0-9_=+/@.\-]{1,1024}$/, "Not a valid event id").describe("Event id");
const instant = z.iso.datetime({ offset: true }).describe("ISO 8601 date-time with offset, for example 2026-12-12T09:00:00+10:00");
const when = z
  .union([z.iso.datetime({ offset: true }), z.iso.date()])
  .describe("ISO 8601 date-time with offset (2026-12-12T09:00:00+10:00), or a date (2026-12-12) for an all-day event");
const zone = z
  .string()
  .refine((tz) => {
    try {
      new Intl.DateTimeFormat("en", { timeZone: tz });
      return true;
    } catch {
      return false;
    }
  }, "Not a known time zone");
// The Invites check and a provider may take the address out of the text in different ways, so text they read differently is refused.
const oneReading = (s: string) => {
  try {
    const read = mailboxes(s, false);
    return read.length === 1 && recipient(s).emailAddress!.address!.toLowerCase() === read[0].address.toLowerCase() && !/\S@\S/.test(read[0].name.toLowerCase().replaceAll(read[0].address.toLowerCase(), ""));
  } catch {
    return false;
  }
};
const attendees = stringList(z.array(z.string().min(1).max(320).refine(oneReading, "Not a clear attendee address. Give only the address, for example guest@example.com")).max(50));

const isDate = (s: string) => !s.includes("T");
const startsBeforeEnd = (a: { start?: string; end?: string }) => !a.start || !a.end || Date.parse(a.end) > Date.parse(a.start);
const sameKind = (a: { start?: string; end?: string }) => !a.start || !a.end || isDate(a.start) === isDate(a.end);
const endAfterStart = { message: "end must be after start", path: ["end"] };
const kindsMatch = { message: "start and end must both be date-times, or both dates for an all-day event", path: ["end"] };

const listCalendarsInput = z.object({ account });
const listEventsInput = z
  .object({
    account,
    calendar_id: calendarId.optional().describe("Calendar id from list_calendars. Leave it out to cover every calendar of the account."),
    start: instant,
    end: instant,
    query: z.string().min(1).max(200).optional().describe("Free text to match in event titles and details"),
    max_results: z.number().int().min(1).max(250).default(50),
  })
  .refine(startsBeforeEnd, endAfterStart);
const getEventInput = z.object({ account, event_id: eventId, calendar_id: optionalCalendar });
const accountList = z.array(z.string().min(1)).min(1).max(50);
const findFreeTimeInput = z
  .object({
    account: z
      .union([z.string().min(1), accountList])
      .transform((v) => (typeof v === "string" && /[,[]/.test(v) ? listFromString(v) : v))
      .pipe(z.union([z.string(), accountList]))
      .describe('Account alias or email address, "default", "all", or a list of accounts, for the time free in all of them'),
    start: instant,
    end: instant,
    duration_minutes: z.number().int().min(5).max(1440).describe("Length of the free time wanted"),
    calendar_ids: stringList(z.array(calendarId).min(1).max(20)).optional().describe("Calendars to check, for one account only. Defaults to the account's main calendar."),
  })
  .refine(startsBeforeEnd, endAfterStart)
  .refine((a) => typeof a.account === "string" || !a.account.some((s) => s.toLowerCase() === "all"), { message: 'Give "all" on its own, not in a list', path: ["account"] })
  .refine((a) => !a.calendar_ids || (typeof a.account === "string" ? a.account.toLowerCase() !== "all" : a.account.length === 1), { message: "Calendar ids belong to one account: name that account, or leave out calendar_ids", path: ["calendar_ids"] });
const createEventInput = z
  .object({
    account,
    calendar_id: optionalCalendar,
    title: z.string().min(1).max(1024),
    start: when,
    end: when,
    timezone: zone.optional().describe("IANA time zone the event is kept in, for example Australia/Brisbane. Without it Google uses the calendar's zone and Microsoft uses UTC."),
    location: z.string().max(1024).optional(),
    description: z.string().max(10_000).optional(),
    attendees: attendees.optional().describe("Email addresses to invite. Invitations are sent, so this needs the Invites switch."),
  })
  .refine(sameKind, kindsMatch)
  .refine(startsBeforeEnd, endAfterStart);
const updateEventInput = z
  .object({
    account,
    event_id: eventId,
    calendar_id: optionalCalendar,
    title: z.string().min(1).max(1024).optional(),
    start: when.optional(),
    end: when.optional(),
    timezone: zone.optional().describe("IANA time zone to keep the event in, for example Australia/Brisbane. Defaults to the event's own zone."),
    location: z.string().max(1024).optional().describe("New location; an empty string clears it"),
    description: z.string().max(10_000).optional().describe("New description; an empty string clears it"),
    attendees: attendees.optional().describe("Replaces the whole attendee list; [] removes everyone. Changing attendees needs the Invites switch."),
  })
  .refine((a) => [a.title, a.start, a.timezone, a.location, a.description, a.attendees].some((v) => v !== undefined), "Give at least one field to change")
  .refine((a) => (a.start === undefined) === (a.end === undefined), { message: "Give start and end together", path: ["end"] })
  .refine(sameKind, kindsMatch)
  .refine(startsBeforeEnd, endAfterStart);
const deleteEventInput = z.object({ account, event_id: eventId, calendar_id: optionalCalendar });
const respondEventInput = z.object({
  account,
  event_id: eventId,
  calendar_id: optionalCalendar,
  response: z.enum(["accept", "tentative", "decline"]),
  comment: z.string().max(1000).optional().describe("Short note for the organiser"),
});

export type ListCalendarsArgs = z.infer<typeof listCalendarsInput>;
export type ListEventsArgs = z.infer<typeof listEventsInput>;
export type GetEventArgs = z.infer<typeof getEventInput>;
export type FindFreeTimeArgs = z.infer<typeof findFreeTimeInput>;
export type CreateEventArgs = z.infer<typeof createEventInput>;
export type UpdateEventArgs = z.infer<typeof updateEventInput>;
export type DeleteEventArgs = z.infer<typeof deleteEventInput>;
export type RespondEventArgs = z.infer<typeof respondEventInput>;

/**
 * What a provider implements. Arguments arrive already validated by the row's input.
 * listEvents may return up to max_results per calendar; the row merges, sorts by start and cuts to max_results.
 * listCalendars and listEvents make at most ctx.callBudget provider calls, primary calendar first, and report in `skipped` what that left out.
 * findFreeTime returns free ranges of at least duration_minutes inside start..end.
 */
export interface CalendarApi {
  listCalendars(ctx: ToolCtx, a: ListCalendarsArgs): Promise<{ calendars: CalendarInfo[]; skipped?: Skipped }>;
  listEvents(ctx: ToolCtx, a: ListEventsArgs): Promise<{ events: CalendarEvent[]; skipped?: Skipped; sortedByInstant?: boolean }>;
  getEvent(ctx: ToolCtx, a: GetEventArgs): Promise<CalendarEvent>;
  /** Whether a change to the stored event would reach anyone else: another guest, a guest list held back, or another organiser. */
  involvesOthers(ctx: ToolCtx, a: GetEventArgs): Promise<boolean>;
  findFreeTime(ctx: ToolCtx, a: FindFreeTimeArgs): Promise<TimeRange[]>;
  createEvent(ctx: ToolCtx, a: CreateEventArgs): Promise<CalendarEvent>;
  updateEvent(ctx: ToolCtx, a: UpdateEventArgs): Promise<CalendarEvent>;
  deleteEvent(ctx: ToolCtx, a: DeleteEventArgs): Promise<void>;
  respondEvent(ctx: ToolCtx, a: RespondEventArgs): Promise<void>;
}

// Keyed by Provider, so a new provider fails to compile here until it has a CalendarApi.
const APIS: Record<Provider, CalendarApi | undefined> = { google: googleCalendar, microsoft: outlookCalendar, zoho: zohoCalendar };

const shown = (ctx: ToolCtx, e: CalendarEvent): CalendarEvent => ({ ...e, description: e.description ? untrusted(ctx.alias, e.id, e.description) : null });

const invitesOthers = (ctx: ToolCtx, emails: string[] = []) => emails.some((s) => bareAddress(s).toLowerCase() !== ctx.email.toLowerCase());

// A date has no offset. The request's own offset puts an all-day event at the start of its day among the timed ones.
const startsAt = (e: CalendarEvent, rangeStart: string) => Date.parse(e.all_day ? `${e.start}T00:00:00${rangeStart.endsWith("Z") ? "Z" : rangeStart.slice(-6)}` : e.start);

// Google and Outlook answer in whole seconds, so the window and the ranges are compared that way.
const wholeSeconds = ({ start, end }: TimeRange): TimeRange => ({ start: start.replace(/\.\d+/, ""), end: end.replace(/\.\d+/, "") });

// The time outside an account's free ranges, which come in order. Gaps too short to be listed count as busy, as no common range could fit there.
const busyAround = (free: TimeRange[], a: FindFreeTimeArgs): TimeRange[] =>
  Array.from({ length: free.length + 1 }, (_, i) => ({ start: free[i - 1]?.end ?? a.start, end: free[i]?.start ?? a.end }));

// Each provider uses the same row logic after the hub checks its grants and switches.
type Row<S extends z.ZodObject<z.ZodRawShape>> = Omit<ToolDef, "handler" | "outlook" | "input" | "withAttendees"> & {
  input: S;
  run: (api: CalendarApi, ctx: ToolCtx, a: z.infer<S>) => Promise<object>;
  withAttendees?: (api: CalendarApi, ctx: ToolCtx, a: z.infer<S>) => Promise<boolean>;
};
const row = <S extends z.ZodObject<z.ZodRawShape>>({ run, withAttendees, ...def }: Row<S>): ToolDef => ({
  ...def,
  handler: async (ctx, a) => ({ account: ctx.alias, ...(await run(googleCalendar, ctx, a)) }),
  outlook: async (ctx, a) => ({ account: ctx.alias, ...(await run(outlookCalendar, ctx, a)) }),
  zoho: async (ctx, a) => ({ account: ctx.alias, ...(await run(zohoCalendar, ctx, a)) }),
  ...(withAttendees ? { withAttendees: (ctx: ToolCtx, a: z.infer<S>) => {
    const api = APIS[ctx.provider];
    if (!api) throw new ToolError("Calendar is not available for this provider.");
    return withAttendees(api, ctx, a);
  } } : {}),
});

// The Zoho handlers of these tools read the event first, to refuse a repeating one.
const readsZohoEvent = (provider: Provider, args?: { calendar_id?: string }) =>
  provider === "zoho" ? [ZOHO_CALENDAR_SCOPES.events, ...(!args?.calendar_id ? [ZOHO_CALENDAR_SCOPES.calendar] : [])] : [];

export const CALENDAR_TOOLS: ToolDef[] = [
  row({
    name: "list_calendars",
    zohoScope: ZOHO_CALENDAR_SCOPES.calendar,
    title: "List calendars",
    group: "calendar",
    scope: CALENDAR_SCOPES.read,
    msScope: MS_CALENDAR_SCOPES.read,
    allowAll: true,
    readOnly: true,
    description: 'List the calendars of an account, with their ids for the other calendar tools. `account` may be "all".',
    input: listCalendarsInput,
    run: async (api, ctx, a) => {
      const { calendars, skipped } = await api.listCalendars(ctx, a);
      return { calendars, ...(skipped && { truncated: truncatedNote(skipped) }) };
    },
  }),
  row({
    name: "list_events",
    zohoScope: ZOHO_CALENDAR_SCOPES.events,
    requiredScopes: (provider, args) => provider === "zoho" && !args?.calendar_id ? [ZOHO_CALENDAR_SCOPES.calendar] : [],
    title: "List events",
    group: "calendar",
    scope: CALENDAR_SCOPES.read,
    msScope: MS_CALENDAR_SCOPES.read,
    allowAll: true,
    readOnly: true,
    description:
      'List events between start and end, soonest first, across every calendar of the account unless calendar_id is given. Repeating events are listed once per occurrence. `account` may be "all". Times carry their offset; all-day events use dates with an exclusive end.',
    input: listEventsInput,
    run: async (api, ctx, a) => {
      const { events, skipped, sortedByInstant } = await api.listEvents(ctx, a);
      if (!sortedByInstant) events.sort((x, y) => startsAt(x, a.start) - startsAt(y, a.start));
      return {
        events: events.slice(0, a.max_results).map((e) => shown(ctx, e)),
        more: events.length > a.max_results,
        ...(skipped && { truncated: truncatedNote(skipped, a.calendar_id ? " Use a shorter range to read the rest." : " Name a calendar with calendar_id to read it in full.") }),
      };
    },
  }),
  row({
    name: "get_event",
    zohoScope: ZOHO_CALENDAR_SCOPES.events,
    requiredScopes: (provider, args) => provider === "zoho" && !args?.calendar_id ? [ZOHO_CALENDAR_SCOPES.calendar] : [],
    title: "Get event",
    group: "calendar",
    scope: CALENDAR_SCOPES.read,
    msScope: MS_CALENDAR_SCOPES.read,
    readOnly: true,
    description: "Get one event with its attendees, organiser, repeat rule and description.",
    input: getEventInput,
    run: async (api, ctx, a) => ({ event: shown(ctx, await api.getEvent(ctx, a)) }),
  }),
  row({
    name: "find_free_time",
    zohoScope: ZOHO_CALENDAR_SCOPES.freebusy,
    title: "Find free time",
    group: "calendar",
    scope: CALENDAR_SCOPES.read,
    msScope: MS_CALENDAR_SCOPES.read,
    allowAll: true,
    readOnly: true,
    description:
      'Find free time of at least duration_minutes between start and end, from the busy times of the account\'s main calendar or the calendars named. Zoho checks all calendars and does not accept calendar_ids. With `account` "all" or a list, `free` is the time free in every account in `checked`, at most 10. `complete` is false when an account is in `not_checked` (switched off, not allowed or past 10) or `errors` (could not be read): name it, as the times are not confirmed for it.',
    input: findFreeTimeInput,
    combine: (results: { free: TimeRange[] }[], asked: FindFreeTimeArgs) => {
      const a = { ...asked, ...wholeSeconds(asked) };
      return { free: freeRanges(results.flatMap((r) => busyAround(r.free.map(wholeSeconds), a)), a.start, a.end, a.duration_minutes) };
    },
    run: async (api, ctx, a) => ({ free: await api.findFreeTime(ctx, a) }),
  }),
  row({
    name: "create_event",
    zohoScope: ZOHO_CALENDAR_SCOPES.create,
    requiredScopes: (provider, args) => provider === "zoho" && !args?.calendar_id ? [ZOHO_CALENDAR_SCOPES.calendar] : [],
    title: "Create event",
    group: "calendar_edit",
    scope: CALENDAR_SCOPES.events,
    msScope: MS_CALENDAR_SCOPES.readWrite,
    description:
      "Create an event. Give date-times with offset, or dates (end exclusive) for an all-day event. An event with attendees sends invitations and needs the Invites switch.",
    input: createEventInput,
    withAttendees: async (_api, ctx, a) => invitesOthers(ctx, a.attendees),
    run: async (api, ctx, a) => ({ event: shown(ctx, await api.createEvent(ctx, a)) }),
  }),
  row({
    name: "update_event",
    zohoScope: ZOHO_CALENDAR_SCOPES.update,
    requiredScopes: readsZohoEvent,
    title: "Update event",
    group: "calendar_edit",
    scope: CALENDAR_SCOPES.events,
    msScope: MS_CALENDAR_SCOPES.readWrite,
    description:
      "Change an event. Only the fields given change; start and end go together. Changing an event that has attendees sends them updates and needs the Invites switch, as does an event someone else organises. A Microsoft online meeting's description cannot be changed. Zoho always requires the Invites switch and cannot replace attendees or change a repeating event through this tool.",
    input: updateEventInput,
    // attendees: [] on an event with guests cancels it for them, so the stored event is checked as well.
    withAttendees: async (api, ctx, a) => invitesOthers(ctx, a.attendees) || (await api.involvesOthers(ctx, a)),
    run: async (api, ctx, a) => ({ event: shown(ctx, await api.updateEvent(ctx, a)) }),
  }),
  row({
    name: "delete_event",
    zohoScope: ZOHO_CALENDAR_SCOPES.delete,
    requiredScopes: readsZohoEvent,
    title: "Delete event",
    group: "calendar_edit",
    scope: CALENDAR_SCOPES.events,
    msScope: MS_CALENDAR_SCOPES.readWrite,
    destructive: true,
    description: "Delete an event. Deleting an event that has attendees tells them it is cancelled and needs the Invites switch, as does an event someone else organises. Zoho always requires the Invites switch and cannot delete a repeating event through this tool.",
    input: deleteEventInput,
    withAttendees: (api, ctx, a) => api.involvesOthers(ctx, a),
    run: async (api, ctx, a) => {
      await api.deleteEvent(ctx, a);
      return { event_id: a.event_id, deleted: true };
    },
  }),
  row({
    name: "respond_event",
    zohoScope: ZOHO_CALENDAR_SCOPES.update,
    requiredScopes: readsZohoEvent,
    title: "Respond to invitation",
    group: "invite",
    scope: CALENDAR_SCOPES.events,
    msScope: MS_CALENDAR_SCOPES.readWrite,
    description: "Accept, tentatively accept or decline an invitation, with an optional note for the organiser. Zoho does not support a note or a repeating event through this tool.",
    input: respondEventInput,
    run: async (api, ctx, a) => {
      await api.respondEvent(ctx, a);
      return { event_id: a.event_id, response: a.response };
    },
  }),
];
