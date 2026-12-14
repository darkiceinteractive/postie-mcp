import { fromB64, toB64Url } from "./crypto";
import { canonical, ERR, EventError } from "./events";

const invalid = (message = "Invalid calendar event cursor or arguments"): never => { throw new EventError(ERR.InvalidParams, message); };
const hashPattern = /^[a-f0-9]{64}$/;
export const CALENDAR_EVENT_TYPE = {
  name: "calendar.changed",
  description: "A bounded calendar snapshot changed. Poll again and use list_events to read the current calendar; no event contents are included.",
  delivery: ["poll", "webhook"],
  inputSchema: { type: "object", properties: { account: { type: "string" }, calendar_id: { type: "string" }, start: { type: "string", format: "date-time" }, end: { type: "string", format: "date-time" } }, required: ["account", "calendar_id", "start", "end"], additionalProperties: false },
  payloadSchema: { type: "object", properties: { message: { type: "string" } }, required: ["message"], additionalProperties: false },
};
export type CalendarPollArgs = { account: string; calendar_id: string; start: string; end: string };
export function calendarPollArgs(input: unknown): CalendarPollArgs {
  if (!input || typeof input !== "object" || Array.isArray(input)) return invalid();
  const value = input as Record<string, unknown>;
  if (Object.keys(value).length !== 4 || !["account", "calendar_id", "end", "start"].every(key => Object.hasOwn(value, key))) return invalid();
  const { account, calendar_id, start, end } = value;
  if (typeof account !== "string" || !account.trim() || account.trim() !== account || account.length > 200 || ["all", "default"].includes(account.toLowerCase()) ||
      typeof calendar_id !== "string" || !/^(?!\.{1,2}$)[A-Za-z0-9_=+/@.#-]{1,512}$/.test(calendar_id) ||
      typeof start !== "string" || typeof end !== "string" || !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)$/.test(start) || !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)$/.test(end)) return invalid();
  const from = Date.parse(start), to = Date.parse(end);
  if (!Number.isFinite(from) || !Number.isFinite(to) || to <= from || to - from > 7 * 86_400_000) return invalid("Calendar window must be positive and no longer than seven days");
  return { account, calendar_id, start, end };
}
export async function digest(value: unknown): Promise<string> {
  const data = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(canonical(value)));
  return [...new Uint8Array(data)].map(x => x.toString(16).padStart(2, "0")).join("");
}
export async function calendarBinding(provider: string, accountId: string, args: CalendarPollArgs) {
  return digest(["calendar.changed", provider, accountId, args.calendar_id, args.start, args.end]);
}
type Cursor = { v: 1; b: string; s: string; q: number; c: string };
export async function encodeCalendarCursor(binding: string, snapshot: string, sequence: number): Promise<string> {
  const c = await digest([1, binding, snapshot, sequence]);
  return toB64Url(new TextEncoder().encode(JSON.stringify({ v: 1, b: binding, s: snapshot, q: sequence, c })));
}
export async function decodeCalendarCursor(raw: unknown, binding: string): Promise<Cursor | null> {
  if (raw === undefined || raw === null) return null;
  if (typeof raw !== "string" || raw.length > 1000 || !/^[A-Za-z0-9_-]+$/.test(raw)) return invalid();
  try {
    const value = JSON.parse(new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(fromB64(raw.replace(/-/g, "+").replace(/_/g, "/")))) as Cursor;
    if (!value || Object.keys(value).sort().join(",") !== "b,c,q,s,v" || value.v !== 1 || value.b !== binding || typeof value.s !== "string" || typeof value.c !== "string" || !hashPattern.test(value.b) || !hashPattern.test(value.s) || !hashPattern.test(value.c) || !Number.isSafeInteger(value.q) || value.q < 0 || value.c !== await digest([1, value.b, value.s, value.q])) return invalid();
    return value;
  } catch { return invalid(); }
}
export async function calendarSnapshot(result: unknown): Promise<string> {
  if (!result || typeof result !== "object" || Array.isArray(result)) throw new EventError(ERR.ResourceExhausted, "Calendar snapshot is incomplete");
  const data = result as Record<string, unknown>;
  if (data.more !== false || data.truncated || data.errors || !Array.isArray(data.events) || data.events.length > 250) throw new EventError(ERR.ResourceExhausted, "Calendar snapshot is incomplete; choose a smaller window");
  const entries = data.events.map((item: unknown) => {
    if (!item || typeof item !== "object" || Array.isArray(item)) throw new EventError(ERR.ResourceExhausted, "Calendar snapshot is invalid");
    const e = item as Record<string, unknown>;
    const nullableString = (value: unknown) => value === null || typeof value === "string";
    const person = (value: unknown) => !!value && typeof value === "object" && !Array.isArray(value) && typeof (value as Record<string, unknown>).email === "string" && nullableString((value as Record<string, unknown>).name);
    if (typeof e.id !== "string" || !e.id || typeof e.calendar !== "string" || typeof e.title !== "string" || typeof e.start !== "string" || typeof e.end !== "string" || !Number.isFinite(Date.parse(e.start)) || !Number.isFinite(Date.parse(e.end)) || Date.parse(e.start) >= Date.parse(e.end) || typeof e.all_day !== "boolean" || !nullableString(e.timezone) || !nullableString(e.location) || !nullableString(e.description) || !nullableString(e.link) || !(e.organiser === null || person(e.organiser)) || !Array.isArray(e.attendees) || e.attendees.some(x => !person(x) || typeof x.response !== "string") || (e.recurrence !== null && (!Array.isArray(e.recurrence) || e.recurrence.some(x => typeof x !== "string")))) throw new EventError(ERR.ResourceExhausted, "Calendar snapshot is invalid");
    // The first line of the generated description wrapper includes a mutable account alias.
    const description = typeof e.description === "string" && e.description.startsWith("<<<UNTRUSTED_EMAIL_CONTENT account=")
      ? e.description.slice(e.description.indexOf("\n") + 1) : e.description;
    return canonical({ id: e.id, calendar: e.calendar, title: e.title, start: e.start, end: e.end, timezone: e.timezone, all_day: e.all_day, location: e.location, description, link: e.link, organiser: e.organiser, attendees: e.attendees.map(canonical).sort(), occurrence: e.occurrence ?? null, recurrence: Array.isArray(e.recurrence) ? [...e.recurrence].sort() : null });
  }).sort();
  return digest(entries);
}
