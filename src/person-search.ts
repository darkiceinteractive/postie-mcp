import { z } from "zod";

const safeName = /^[\p{L}\p{N} .'-]+$/u;
const safeEmail = /^[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+$/;
const instant = z.string().datetime({ offset: true });
export const personInput = z.object({
  name: z.string().trim().min(2).max(100).regex(safeName).describe("Person's name, plain text"),
  email: z.string().max(254).regex(safeEmail).optional().describe("Exact email to select a person when names are ambiguous"),
  account: z.string().min(1).max(320).default("all").describe('Account alias or "all"'),
  area: z.enum(["all", "contacts", "mail", "calendar", "files"]).default("all").describe("Narrow a follow-up search to one area"),
  start: instant.optional().describe("Calendar window start, ISO date-time with offset"),
  end: instant.optional().describe("Calendar window end, ISO date-time with offset"),
}).strict();

type Obj = Record<string, unknown>;
const obj = (v: unknown): Obj => v && typeof v === "object" && !Array.isArray(v) ? v as Obj : {};
const items = (v: unknown): Obj[] => Array.isArray(v) ? v.map(obj) : [];
const text = (v: unknown) => typeof v === "string" ? v : "";
const norm = (v: string) => v.trim().toLocaleLowerCase();
const address = (v: unknown) => typeof v === "string" && safeEmail.test(v) ? norm(v) : "";

/** Stages only existing, gated read tools. Results are candidates, not identity proof. */
export async function findPerson(
  input: z.infer<typeof personInput>,
  invoke: (tool: string, args: Record<string, unknown>) => Promise<{ ok: boolean; text: string }>,
  ready: (tool: string, account: string) => boolean,
  aliases: string[],
  step?: (tool: string, account: string) => unknown,
): Promise<unknown> {
  const parsed = personInput.parse(input);
  const selected = parsed.account === "all" ? [...new Set(aliases)] : aliases.filter(a => norm(a) === norm(parsed.account));
  const accounts = selected.slice(0, 5);
  const now = Date.now();
  const start = parsed.start ?? new Date(now - 15 * 86400000).toISOString();
  const end = parsed.end ?? new Date(now + 15 * 86400000).toISOString();
  if (Date.parse(start) >= Date.parse(end) || Date.parse(end) - Date.parse(start) > 31 * 86400000) throw new Error("Calendar window must be ordered and at most 31 days; repeat with another window for earlier or later events.");

  let calls = 0;
  const coverage: Array<{ account: string; area: string; state: string; setup?: unknown }> = [];
  async function call(tool: string, account: string, args: Obj): Promise<Obj | undefined> {
    if (!ready(tool, account)) { coverage.push({ account, area: tool, state: "unavailable: see postie_status", setup: step?.(tool, account) }); return; }
    if (calls >= 20) { coverage.push({ account, area: tool, state: "call budget reached" }); return; }
    calls++;
    try {
      const response = await invoke(tool, { account, ...args });
      if (!response.ok) throw new Error();
      const result: unknown = JSON.parse(response.text);
      if (!result || typeof result !== "object" || Array.isArray(result)) throw new Error();
      const resultObj = obj(result);
      coverage.push({ account, area: tool, state: resultObj.more || resultObj.truncated || resultObj.note ? "partial" : "searched one bounded page" });
      return resultObj;
    } catch { coverage.push({ account, area: tool, state: "failed" }); return; }
  }

  const candidates: Array<{ account: string; id: string; name: string; emails: string[] }> = [];
  async function batches<T>(values: T[], task: (v: T) => Promise<void>) {
    for (let i = 0; i < values.length; i += 3) await Promise.all(values.slice(i, i + 3).map(task));
  }
  if (parsed.area === "contacts" || parsed.area === "all") await batches(accounts, async account => {
    const result = await call("search_contacts", account, { query: parsed.email ?? parsed.name, include_suggested: false, max_results: 20 });
    for (const contact of items(result?.contacts)) {
      const emails = Array.isArray(contact.emails) ? contact.emails.map(address).filter(Boolean) : [];
      if (parsed.email ? !emails.includes(norm(parsed.email)) : norm(text(contact.name)) !== norm(parsed.name)) continue;
      candidates.push({ account, id: text(contact.id), name: text(contact.name), emails });
    }
  });
  const emails = [...new Set(candidates.flatMap(c => c.emails))];
  const chosen = parsed.email ? norm(parsed.email) : emails.length === 1 ? emails[0] : undefined;
  const ambiguous = !parsed.email && (emails.length > 1 || candidates.some(c => c.emails.length === 0));
  const mail: Obj[] = [], events: Obj[] = [], files: Obj[] = [];
  await batches(accounts, async account => {
    if (!ambiguous && (parsed.area === "all" || parsed.area === "mail")) {
      const result = await call("search", account, { query: chosen ?? `"${parsed.name}"`, max_results: 10, include_spam_trash: false, detail: "compact" });
      for (const thread of items(result?.threads)) if (text(thread.thread_id)) mail.push({
        account, thread_id: thread.thread_id, subject: text(thread.subject).slice(0, 200), date: text(thread.date).slice(0, 80),
        match: chosen ? "email search candidate, verify participants" : "name only, verify identity",
      });
    } else if ((!chosen || ambiguous) && (parsed.area === "all" || parsed.area === "mail")) {
      coverage.push({ account, area: "search", state: "needs an exact email" });
    }
    if (!ambiguous && (parsed.area === "all" || parsed.area === "calendar")) {
      const calendar = await call("list_events", account, { start, end, max_results: 50 });
      for (const event of items(calendar?.events)) {
        const people = [...items(event.attendees), obj(event.organiser)];
        if (people.some(p => chosen ? address(p.email) === chosen : norm(text(p.name)) === norm(parsed.name))) {
          events.push({ account, event_id: event.id, calendar_id: event.calendar, title: text(event.title).slice(0, 200),
            start: event.start, end: event.end, match: chosen ? "participant email" : "participant name only, verify identity" });
        }
      }
    } else if ((!chosen || ambiguous) && (parsed.area === "all" || parsed.area === "calendar")) {
      coverage.push({ account, area: "list_events", state: "needs an exact email" });
    }
    if (parsed.area !== "all" && parsed.area !== "files") return;
    const found = await call("search_files", account, { query: parsed.name, max_results: 20 });
    for (const file of items(found?.files)) {
      const name = text(file.name);
      if (!name || !text(file.id)) continue;
      const match = chosen && address(file.owner) === chosen ? "owner email"
        : norm(name).includes(norm(parsed.name)) ? "name candidate, verify identity"
        : "provider index candidate, verify identity";
      const mime = text(file.mime_type);
      const follow_up = /(?:google-apps\.document|wordprocessingml|msword)/i.test(mime) ? "read_document" : /(?:google-apps\.spreadsheet|spreadsheetml|excel)/i.test(mime) ? "get_workbook then read_range" : "get_file";
      files.push({ account, file_id: file.id, name: name.slice(0, 300), mime_type: mime.slice(0, 128), follow_up, match,
        access: step?.(follow_up.endsWith("read_range") ? "read_range" : follow_up, account) });
    }
  });
  return {
    person: { name: parsed.name, email: ambiguous ? null : chosen ?? null }, candidates, ambiguous,
    mail, appointments: events, files, coverage, calls,
    calendar_window: { start, end }, remaining_accounts: selected.slice(5),
    partial: true,
    notes: ["Search is bounded and may miss results. Mail and file matches are candidates, not proof of identity.", "Documents and spreadsheets are not opened automatically. Select a file and use the listed read tool.", "File discovery uses the provider index for the name. It does not enumerate all files owned by the person or scan every cell.", "Use postie_status for unavailable areas or accounts.", ...(selected.length > accounts.length ? ["Only the first five accounts were searched."] : []), ...(!selected.length ? ["No matching account was available."] : [])],
  };
}
