import { INERT_ID, PREFIX, words } from "../lib.mjs";

export const area = "calendar";
export const tools = ["list_calendars", "create_event", "get_event", "list_events", "find_free_time", "update_event", "delete_event"];

const HOUR = 3_600_000, DAY = 24 * HOUR;
const iso = (ms) => new Date(ms).toISOString().replace(/\.\d{3}Z$/, "Z");
/** Tomorrow at a fixed hour, so events never land in the past and are easy to find again. */
const slot = (hour) => Math.floor(Date.now() / DAY) * DAY + DAY + hour * HOUR;

export const eventUndo = (d) => ({
  id: d.event.id, tool: "delete_event", args: { event_id: d.event.id, ...(d.event.calendar ? { calendar_id: d.event.calendar } : {}) }, check: (r) => r.deleted === true,
});
export const eventTimes = (hour) => ({ start: iso(slot(hour)), end: iso(slot(hour) + HOUR / 2) });
export const sameEvent = (event, want) => event.title === want.title && Date.parse(event.start) === Date.parse(want.start) && Date.parse(event.end) === Date.parse(want.end) &&
  (event.location ?? "") === (want.location ?? "") && words(event.description) === words(want.description);

/** Events with the runner's prefix over the last two months and the coming week. */
export async function find(t) {
  if (!t.can("list_events") || !(await canDelete(t))) return [];
  const page = await t.step("list_events", { start: iso(Date.now() - 60 * DAY), end: iso(Date.now() + 8 * DAY), max_results: 250 }, { cleanup: true, quiet: true, step: "find" });
  return (page?.events ?? []).filter((e) => e.title.startsWith(PREFIX)).map((event) => ({ ...eventUndo({ event }), name: event.title, guests: () => hasGuests(t, event) }));
}

/** Deleting an event tells its guests. A Zoho listing may leave them out, so there the event is read too, and held if it cannot be. */
async function hasGuests(t, event) {
  const others = (e) => (e.attendees ?? []).some((a) => String(a.email).toLowerCase() !== t.address);
  if (others(event)) return true;
  if (t.provider !== "zoho") return false;
  const { ok, data } = await t.attempt("get_event", eventUndo({ event }).args, { cleanup: true });
  return !ok || others(data.event);
}

/** Zoho deletes an event only with the Invites switch on. The probe names no real event. */
export async function canDelete(t) {
  if (!t.can("delete_event")) return false;
  if (t.provider !== "zoho") return true;
  t.zohoInvites ??= (await t.attempt("delete_event", { event_id: INERT_ID }, { cleanup: true })).cls !== "needs_invites";
  return t.zohoInvites;
}

/** Free time tomorrow. With `busy`, none of it may overlap that event. */
async function freeTime(t, busy) {
  const clear = (slot) => !busy || Date.parse(slot.end) <= Date.parse(busy.start) || Date.parse(slot.start) >= Date.parse(busy.end);
  await t.step("find_free_time", { start: iso(slot(0)), end: iso(slot(23)), duration_minutes: 15 }, {
    tries: busy ? 4 : 1, check: (d) => Array.isArray(d.free) && (!busy || d.free.length > 0) && d.free.every(clear), ...(busy ? { step: "around_event" } : {}),
  });
}

export async function run(t) {
  await t.step("list_calendars", {}, { check: (d) => d.calendars.length > 0 });
  if (!(await canDelete(t))) {
    if (t.can("delete_event")) await t.refused("delete_event", { event_id: INERT_ID }, { expect: "needs_invites" });
    if (t.can("create_event")) t.note("create_event", "skipped", "no_cleanup");
    return freeTime(t);
  }

  // With Invites off, an event with a guest must be refused and must not appear.
  if (t.can("create_event") && t.isOff("respond_event") && t.other) {
    const title = `${t.prefix} gate invite`;
    const clean = async () => (await t.purge(await find(t), (name) => name === title, "cleanup")).found === 0;
    await t.refused("create_event", { title, ...eventTimes(1), attendees: [t.other.address] }, { expect: "needs_invites", verify: clean, undo: eventUndo, kind: "create_event", step: "invite_gate" });
  }

  const want = { title: `${t.prefix} event`, ...eventTimes(3), location: "Test room", description: "Made by the live tests." };
  const created = await t.step("create_event", { ...want, timezone: "UTC" }, { undo: eventUndo, check: (d) => sameEvent(d.event, want) });
  if (!created) return freeTime(t);
  const target = eventUndo(created).args;
  await t.step("get_event", target, { tries: 3, check: (d) => sameEvent(d.event, want) });
  await t.step("list_events", { start: iso(slot(0)), end: iso(slot(23)), max_results: 250 }, { tries: 4, check: (d) => d.events.some((e) => e.id === created.event.id && sameEvent(e, want)) });
  await freeTime(t, want);

  const next = { ...want, title: `${t.prefix} event moved`, ...eventTimes(5) };
  if (await t.step("update_event", { ...target, title: next.title, start: next.start, end: next.end, timezone: "UTC" }, { check: (d) => sameEvent(d.event, next) })) {
    await t.step("get_event", target, { tries: 3, check: (d) => sameEvent(d.event, next), step: "after_update" });
  }
  if (await t.undo(created.event.id)) await t.gone("get_event", target);
}
