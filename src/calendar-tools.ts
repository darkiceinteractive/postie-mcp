// The calendar tools: one set of rows, inputs and one event shape for Google Calendar and Outlook calendar.
// The calendar area registers these rows, so hub.ts gates each like a mail row: account status, group switch, then scope.
// Each provider implements CalendarApi. The rows add the account, wrap event descriptions with untrusted(), sort and cap lists,
// so every provider returns the same shape.
// Only `import type` from tools.ts to avoid a value import cycle through the area registry.

import { z } from "zod";
import { googleCalendar } from "./google-calendar";
import { outlookCalendar } from "./outlook-calendar";
import { zohoCalendar } from "./zoho-calendar";
import type { Provider, ToolCtx, ToolDef } from "./tools";
import { bareAddress, stringList, ToolError, untrusted } from "./tool-common";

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
 */
export interface Skipped {
  calendars: number;
  more_calendars?: boolean;
  cut_short?: number;
}

const calendarsWere = (n: number) => `${n} ${n === 1 ? "calendar was" : "calendars were"}`;

function truncatedNote(s: Skipped, forEvents: boolean): string {
  const parts: string[] = [];
  if (s.calendars > 0) parts.push(`${calendarsWere(s.calendars)} not read`);
  if (s.more_calendars) parts.push("the account has more calendars than were listed");
  if (s.cut_short) parts.push(`${calendarsWere(s.cut_short)} not read to the end`);
  const said = parts.join(", and ");
  return `${said[0].toUpperCase()}${said.slice(1)}, to stay within request limits.${forEvents ? " Name a calendar with calendar_id to read it in full." : ""}`;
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
const timezone = z
  .string()
  .refine((tz) => {
    try {
      new Intl.DateTimeFormat("en", { timeZone: tz });
      return true;
    } catch {
      return false;
    }
  }, "Not a known time zone")
  .describe("IANA time zone the event is kept in, for example Australia/Brisbane. Defaults to the calendar's zone.");
const attendees = stringList(z.array(z.string().min(1).max(320)).max(50));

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
const findFreeTimeInput = z
  .object({
    account,
    start: instant,
    end: instant,
    duration_minutes: z.number().int().min(5).max(1440).describe("Length of the free time wanted"),
    calendar_ids: stringList(z.array(calendarId).min(1).max(20)).optional().describe("Calendars to check. Defaults to the account's main calendar."),
  })
  .refine(startsBeforeEnd, endAfterStart);
const createEventInput = z
  .object({
    account,
    calendar_id: optionalCalendar,
    title: z.string().min(1).max(1024),
    start: when,
    end: when,
    timezone: timezone.optional(),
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
    timezone: timezone.optional(),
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
  findFreeTime(ctx: ToolCtx, a: FindFreeTimeArgs): Promise<TimeRange[]>;
  createEvent(ctx: ToolCtx, a: CreateEventArgs): Promise<CalendarEvent>;
  updateEvent(ctx: ToolCtx, a: UpdateEventArgs): Promise<CalendarEvent>;
  deleteEvent(ctx: ToolCtx, a: DeleteEventArgs): Promise<void>;
  respondEvent(ctx: ToolCtx, a: RespondEventArgs): Promise<void>;
}

// Keyed by Provider, so a new provider fails to compile here until it has a CalendarApi.
const APIS: Record<Provider, CalendarApi | undefined> = { google: googleCalendar, microsoft: outlookCalendar, zoho: zohoCalendar };

const shown = (ctx: ToolCtx, e: CalendarEvent): CalendarEvent => ({ ...e, description: e.description ? untrusted(ctx.alias, e.id, e.description) : null });

// Addresses other than the account's own: the people a change would notify.
const others = (ctx: ToolCtx, emails: string[]) => emails.filter((s) => bareAddress(s).toLowerCase() !== ctx.email.toLowerCase());
const storedHasOthers = async (api: CalendarApi, ctx: ToolCtx, a: { account: string; event_id: string; calendar_id?: string }) =>
  others(ctx, (await api.getEvent(ctx, { account: a.account, event_id: a.event_id, calendar_id: a.calendar_id })).attendees.map((p) => p.email)).length > 0;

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
      return { calendars, ...(skipped && { truncated: truncatedNote(skipped, false) }) };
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
      if (!sortedByInstant) events.sort((x, y) => Date.parse(x.start) - Date.parse(y.start));
      return {
        events: events.slice(0, a.max_results).map((e) => shown(ctx, e)),
        more: events.length > a.max_results,
        ...(skipped && { truncated: truncatedNote(skipped, true) }),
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
    readOnly: true,
    description: "Find free time of at least duration_minutes between start and end, from the busy times of the account's main calendar or the calendars named. Zoho checks all calendars and does not accept calendar_ids.",
    input: findFreeTimeInput,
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
    withAttendees: async (_api, ctx, a) => others(ctx, a.attendees ?? []).length > 0,
    run: async (api, ctx, a) => ({ event: shown(ctx, await api.createEvent(ctx, a)) }),
  }),
  row({
    name: "update_event",
    zohoScope: ZOHO_CALENDAR_SCOPES.update,
    requiredScopes: (provider, args) => provider === "zoho" && !args?.calendar_id ? [ZOHO_CALENDAR_SCOPES.calendar] : [],
    title: "Update event",
    group: "calendar_edit",
    scope: CALENDAR_SCOPES.events,
    msScope: MS_CALENDAR_SCOPES.readWrite,
    description:
      "Change an event. Only the fields given change; start and end go together. Changing an event that has attendees sends them updates and needs the Invites switch. Zoho always requires the Invites switch and cannot replace attendees through this tool.",
    input: updateEventInput,
    // attendees: [] on an event with guests cancels it for them, so the stored event is checked as well.
    withAttendees: async (api, ctx, a) => ctx.provider === "zoho" || others(ctx, a.attendees ?? []).length > 0 || (await storedHasOthers(api, ctx, a)),
    run: async (api, ctx, a) => ({ event: shown(ctx, await api.updateEvent(ctx, a)) }),
  }),
  row({
    name: "delete_event",
    zohoScope: ZOHO_CALENDAR_SCOPES.delete,
    requiredScopes: (provider, args) => provider === "zoho" ? [ZOHO_CALENDAR_SCOPES.events, ...(!args?.calendar_id ? [ZOHO_CALENDAR_SCOPES.calendar] : [])] : [],
    title: "Delete event",
    group: "calendar_edit",
    scope: CALENDAR_SCOPES.events,
    msScope: MS_CALENDAR_SCOPES.readWrite,
    destructive: true,
    description: "Delete an event. Deleting an event that has attendees tells them it is cancelled and needs the Invites switch. Zoho always requires the Invites switch.",
    input: deleteEventInput,
    withAttendees: (api, ctx, a) => ctx.provider === "zoho" ? Promise.resolve(true) : storedHasOthers(api, ctx, a),
    run: async (api, ctx, a) => {
      await api.deleteEvent(ctx, a);
      return { event_id: a.event_id, deleted: true };
    },
  }),
  row({
    name: "respond_event",
    zohoScope: ZOHO_CALENDAR_SCOPES.update,
    requiredScopes: (provider, args) => provider === "zoho" && !args?.calendar_id ? [ZOHO_CALENDAR_SCOPES.calendar] : [],
    title: "Respond to invitation",
    group: "invite",
    scope: CALENDAR_SCOPES.events,
    msScope: MS_CALENDAR_SCOPES.readWrite,
    description: "Accept, tentatively accept or decline an invitation, with an optional note for the organiser. Zoho does not support a note through this tool.",
    input: respondEventInput,
    run: async (api, ctx, a) => {
      await api.respondEvent(ctx, a);
      return { event_id: a.event_id, response: a.response };
    },
  }),
];
