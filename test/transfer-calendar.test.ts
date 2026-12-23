import { describe, expect, it } from "vitest";
import { CALENDAR_TOOLS, type CalendarEvent } from "../src/calendar-tools";
import type { ToolCtx } from "../src/tools";

type Provider = "google" | "microsoft" | "zoho";
const pairs: [Provider, Provider][] = [["google", "microsoft"], ["google", "zoho"], ["microsoft", "google"], ["microsoft", "zoho"], ["zoho", "google"], ["zoho", "microsoft"]];
type Event = { id: string; title: string; start: string; end: string; guests: boolean; recurring: boolean };
const sample = (): Event => ({ id: "source", title: "Guest-free appointment", start: "2026-12-20T00:00:00Z", end: "2026-12-20T01:00:00Z", guests: false, recurring: false });
const compact = (s: string) => new Date(s).toISOString().replace(/[-:]/g, "").replace(/\.\d{3}Z$/, "Z");
const expand = (s: string) => `${s.slice(0, 4)}-${s.slice(4, 6)}-${s.slice(6, 8)}T${s.slice(9, 11)}:${s.slice(11, 13)}:${s.slice(13, 15)}Z`;
function fixture(provider: Provider, seeded: boolean) {
  const events = new Map<string, Event>(seeded ? [["source", sample()]] : []);
  const calls: { method: string; path: string; body: any }[] = [];
  let unknownCreate = false;
  let mismatch: "create" | "update" | undefined;
  const raw = (event: Event): any => {
    if (provider === "google") return { id: event.id, summary: event.title, start: { dateTime: event.start }, end: { dateTime: event.end }, ...(event.guests && { attendees: [{ email: "guest@example.test" }] }), ...(event.recurring && { recurrence: ["RRULE:FREQ=DAILY"] }) };
    if (provider === "microsoft") return { id: event.id, subject: event.title, start: { dateTime: event.start.replace(/Z$/, ""), timeZone: "UTC" }, end: { dateTime: event.end.replace(/Z$/, ""), timeZone: "UTC" }, ...(event.guests && { attendees: [{ emailAddress: { address: "guest@example.test" } }] }), ...(event.recurring && { recurrence: { pattern: { type: "daily", interval: 1 }, range: { type: "noEnd" } } }) };
    return { uid: event.id, title: event.title, isallday: false, dateandtime: { start: compact(event.start), end: compact(event.end) }, ...(event.guests && { attendees: [{ email: "guest@example.test" }] }), ...(event.recurring && { rrule: "FREQ=DAILY" }) };
  };
  const request = async (method: string, path: string, options: any = {}) => {
    const body = provider === "zoho" && options.query?.eventdata ? JSON.parse(options.query.eventdata) : options.body;
    calls.push({ method, path, body });
    const id = path.split("/").at(-1)!;
    if (method === "GET") {
      const event = events.get(id); if (!event) throw new Error("Event missing");
      return provider === "zoho" ? { events: [raw(event)] } : raw(event);
    }
    if (method === "POST") {
      const start = provider === "google" ? body.start.dateTime : provider === "microsoft" ? `${body.start.dateTime}Z` : expand(body.dateandtime.start);
      const end = provider === "google" ? body.end.dateTime : provider === "microsoft" ? `${body.end.dateTime}Z` : expand(body.dateandtime.end);
      const event = { id: "created", title: body.summary ?? body.subject ?? body.title, start, end, guests: !!body.attendees?.length, recurring: false };
      events.set(event.id, event);
      if (unknownCreate) throw new Error("Create outcome unknown");
      const answer = raw(event);
      if (mismatch === "create") event.title = "Unexpected destination value";
      return provider === "zoho" ? { events: [answer] } : answer;
    }
    if (method === "PATCH") {
      const event = events.get(id); if (!event) throw new Error("Event missing");
      event.title = body.summary ?? body.subject ?? body.title ?? event.title;
      const answer = raw(event);
      if (mismatch === "update") event.title = "Unexpected destination value";
      return provider === "zoho" ? { events: [answer] } : answer;
    }
    throw new Error(`Unexpected calendar request ${method}`);
  };
  const ctx = { alias: provider, provider, email: `${provider}@example.test`, google: { request }, graph: { request }, zoho: { request: (_service: string, method: string, path: string, options: any) => request(method, path, options) }, callBudget: 36 } as unknown as ToolCtx;
  return { provider, ctx, events, calls, makeCreateAmbiguous: () => { unknownCreate = true; }, mismatchReadback: (phase: "create" | "update") => { mismatch = phase; } };
}
async function call(f: ReturnType<typeof fixture>, name: string, args: Record<string, unknown>): Promise<any> {
  const tool = CALENDAR_TOOLS.find(t => t.name === name)!;
  const parsed = tool.input.parse({ account: f.provider, calendar_id: "calendar", ...args });
  const handler = f.provider === "google" ? tool.handler : f.provider === "microsoft" ? tool.outlook : tool.zoho;
  if (!handler) throw new Error("Missing registered handler");
  return handler(f.ctx, parsed);
}
const comparable = (event: CalendarEvent) => ({ title: event.title, start: Date.parse(event.start), end: Date.parse(event.end), allDay: event.all_day });
const safe = (event: CalendarEvent) => { if (event.attendees.length || event.recurrence) throw new Error("Guests or recurrence require separate handling"); };
type Mapping = { destinationId: string; last: ReturnType<typeof comparable> };
async function sync(source: ReturnType<typeof fixture>, dest: ReturnType<typeof fixture>, mapping: Map<string, Mapping>) {
  const { event: sourceEvent } = await call(source, "get_event", { event_id: "source" });
  safe(sourceEvent);
  const current = comparable(sourceEvent), prior = mapping.get(sourceEvent.id);
  if (!prior) {
    const { event } = await call(dest, "create_event", { title: sourceEvent.title, start: sourceEvent.start, end: sourceEvent.end });
    const { event: verified } = await call(dest, "get_event", { event_id: event.id });
    safe(verified);
    if (JSON.stringify(comparable(verified)) !== JSON.stringify(current)) throw new Error("Create readback mismatch");
    mapping.set(sourceEvent.id, { destinationId: verified.id, last: current });
    return;
  }
  const { event: destination } = await call(dest, "get_event", { event_id: prior.destinationId });
  safe(destination);
  if (JSON.stringify(comparable(destination)) !== JSON.stringify(prior.last)) throw new Error("Destination drift");
  if (JSON.stringify(current) !== JSON.stringify(prior.last)) {
    // This bounded example only propagates title edits; other changes are refused.
    if (current.start !== prior.last.start || current.end !== prior.last.end || current.allDay !== prior.last.allDay) throw new Error("Unsupported source change");
    await call(dest, "update_event", { event_id: prior.destinationId, title: sourceEvent.title });
    const { event: verified } = await call(dest, "get_event", { event_id: prior.destinationId });
    safe(verified);
    if (JSON.stringify(comparable(verified)) !== JSON.stringify(current)) throw new Error("Update readback mismatch");
    mapping.set(sourceEvent.id, { destinationId: verified.id, last: current });
  }
}
describe("one-way guest-free calendar transfer through registered handlers", () => {
  it.each(pairs)("copies %s to %s, propagates a title edit and refuses drift", async (from, to) => {
    const source = fixture(from, true), dest = fixture(to, false), mapping = new Map<string, Mapping>();
    const untouched = { ...sample(), id: "unrelated", title: "Unrelated" }; dest.events.set(untouched.id, { ...untouched });
    await sync(source, dest, mapping);
    await sync(source, dest, mapping);
    expect(dest.calls.filter(x => x.method === "POST")).toHaveLength(1);
    source.events.get("source")!.title = "Changed appointment";
    await sync(source, dest, mapping);
    expect(dest.events.get("created")?.title).toBe("Changed appointment");
    dest.events.get("created")!.title = "Local change";
    source.events.get("source")!.title = "Another change";
    await expect(sync(source, dest, mapping)).rejects.toThrow("Destination drift");
    expect(dest.events.get("created")?.title).toBe("Local change");
    expect(dest.calls.some(x => x.method === "DELETE")).toBe(false);
    expect(dest.events.get("unrelated")).toEqual(untouched);
    expect(source.calls.every(x => x.method === "GET")).toBe(true);
    for (const [i, item] of dest.calls.entries()) if (item.method === "POST" || item.method === "PATCH") {
      expect(item.body.attendees).toBeUndefined();
      expect(dest.calls[i + 1]?.method).toBe("GET");
      expect(dest.calls[i + 1]?.path).toContain("created");
    }
  });
  it.each(["google", "microsoft", "zoho"] as const)("refuses guests and recurrence from %s", async provider => {
    const source = fixture(provider, true), dest = fixture("google", false), mapping = new Map<string, Mapping>();
    source.events.get("source")!.guests = true;
    await expect(sync(source, dest, mapping)).rejects.toThrow("Guests or recurrence");
    source.events.get("source")!.guests = false; source.events.get("source")!.recurring = true;
    await expect(sync(source, dest, mapping)).rejects.toThrow("Guests or recurrence");
    expect(dest.calls).toHaveLength(0);
  });
  it("leaves an ambiguous create unresolved for manual inspection", async () => {
    const source = fixture("google", true), dest = fixture("zoho", false), mapping = new Map<string, Mapping>();
    dest.makeCreateAmbiguous();
    await expect(sync(source, dest, mapping)).rejects.toThrow("Create outcome unknown");
    expect(mapping.size).toBe(0);
    expect(dest.events.size).toBe(1);
    expect(dest.calls.filter(x => x.method === "POST")).toHaveLength(1);
  });
  it.each(pairs)("refuses to map %s to %s when independent create readback differs", async (from, to) => {
    const source = fixture(from, true), dest = fixture(to, false), mapping = new Map<string, Mapping>();
    const untouched = { ...sample(), id: "unrelated" }; dest.events.set(untouched.id, { ...untouched });
    dest.mismatchReadback("create");
    await expect(sync(source, dest, mapping)).rejects.toThrow("Create readback mismatch");
    expect(mapping.size).toBe(0);
    expect(dest.calls.filter(x => x.method === "POST")).toHaveLength(1);
    expect(dest.events.get("unrelated")).toEqual(untouched);
    expect(source.events.get("source")).toEqual(sample());
    expect(source.calls.every(x => x.method === "GET")).toBe(true);
  });
  it.each(pairs)("keeps the last verified mapping when %s to %s update readback differs", async (from, to) => {
    const source = fixture(from, true), dest = fixture(to, false), mapping = new Map<string, Mapping>();
    const untouched = { ...sample(), id: "unrelated" }; dest.events.set(untouched.id, { ...untouched });
    await sync(source, dest, mapping);
    const last = structuredClone(mapping.get("source"));
    source.events.get("source")!.title = "Changed appointment";
    dest.mismatchReadback("update");
    await expect(sync(source, dest, mapping)).rejects.toThrow("Update readback mismatch");
    expect(mapping.get("source")).toEqual(last);
    expect(dest.calls.filter(x => x.method === "PATCH")).toHaveLength(1);
    expect(source.events.get("source")?.title).toBe("Changed appointment");
    expect(source.calls.every(x => x.method === "GET")).toBe(true);
    expect(dest.events.get("unrelated")).toEqual(untouched);
  });
});
