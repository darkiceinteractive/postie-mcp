// Copies between providers by chaining ordinary tools, one way: read at the source, create at the destination, read the copy back on its own,
// then read the source again to see that it did not change. One result per kind and ordered pair.
import { outcomeOf, Stopped } from "../account.mjs";
import { cells, outcomeForState, same, unwrap, words } from "../lib.mjs";
import { canDelete, eventTimes, eventUndo, sameEvent } from "./calendar.mjs";
import { documentUndo } from "./docs.mjs";
import { firstSheet, RANGE, ROWS, workbookUndo, writer, writtenRange } from "./sheets.mjs";

/** A step inside a copy went wrong. The class becomes the class of the whole copy. */
class CopyStopped extends Error {
  constructor(cls) { super(cls); this.cls = cls; }
}

async function must(t, tool, args, options) {
  const { ok, cls, data } = await t.attempt(tool, args, options);
  if (!ok) throw new CopyStopped(cls);
  return data;
}

const event = {
  area: "calendar",
  source: ["create_event", "get_event", "delete_event"],
  target: ["create_event", "list_events", "delete_event"],
  usable: canDelete,
  async create(t) {
    const want = { title: `${t.prefix} copy event`, ...eventTimes(7), location: "Test room", description: "Copied by the live tests." };
    const made = await must(t, "create_event", { ...want, timezone: "UTC" }, { undo: eventUndo });
    return eventUndo(made).args;
  },
  // Exchange gives an event a new revision by itself shortly after it is made, so the stamp alone is not a change to the source.
  async read(t, ref) {
    const { event: e } = await must(t, "get_event", ref, { tries: 3 });
    return e.occurrence ? { ...e, occurrence: { ...e.occurrence, revision: null } } : e;
  },
  async copy(t, e) {
    const fields = { title: e.title, start: e.start, end: e.end, ...(e.timezone ? { timezone: e.timezone } : {}), location: e.location ?? "", description: words(e.description) };
    const made = await must(t, "create_event", fields, { undo: eventUndo });
    const range = { start: e.start, end: new Date(Date.parse(e.end) + 3_600_000).toISOString(), max_results: 250 };
    await must(t, "list_events", range, { tries: 4, check: (d) => d.events.some((x) => x.id === made.event.id && sameEvent(x, e)) });
  },
};

const documentText = {
  area: "docs",
  source: ["create_document", "read_document", "trash_file"],
  target: ["create_document", "read_document", "trash_file"],
  async create(t) {
    const text = "Opening line of the copied document.\nClosing line, with 3 numbers: 4, 5 and 6.";
    const made = await must(t, "create_document", { title: `${t.prefix} copy source`, text }, { undo: documentUndo });
    const ref = { document_id: made.document_id };
    await must(t, "read_document", ref, { tries: 4, check: (d) => words(d.text) === words(text) });
    return ref;
  },
  read: async (t, ref) => {
    const d = await must(t, "read_document", ref, { tries: 3 });
    return { text: unwrap(d.text), revision: d.revision ?? null };
  },
  async copy(t, d, from) {
    const made = await must(t, "create_document", { title: `${t.prefix} copy from ${from}`, text: d.text.trim() }, { undo: documentUndo });
    await must(t, "read_document", { document_id: made.document_id }, { tries: 4, check: (r) => words(r.text) === words(d.text) });
  },
};

async function filledWorkbook(t, title, rows) {
  const made = await must(t, "create_workbook", { title }, { undo: workbookUndo });
  const sheet = firstSheet(await must(t, "get_workbook", { workbook_id: made.workbook_id }, { tries: 4 }));
  const write = writer(t, made.workbook_id, sheet, rows);
  const ref = { workbook_id: made.workbook_id, sheet, range: writtenRange(t, write[0], await must(t, ...write)) };
  await must(t, "read_range", ref, { tries: 4, check: (d) => same(cells(d.values), cells(rows)) });
  return ref;
}

const sheetValues = {
  area: "sheets",
  source: ["create_workbook", "get_workbook", "read_range", "trash_file"],
  target: ["create_workbook", "get_workbook", "read_range", "trash_file"],
  usable: async (t) => !!writer(t, "", "", ROWS),
  create: (t) => filledWorkbook(t, `${t.prefix} copy source`, ROWS),
  read: async (t, ref) => cells((await must(t, "read_range", ref, { tries: 3 })).values),
  copy: (t, rows, from) => filledWorkbook(t, `${t.prefix} copy from ${from}`, rows),
};

export const KINDS = { copy_event: event, copy_document_text: documentText, copy_sheet_values: sheetValues };

/** Why this account cannot take part, or null. */
async function hindrance(t, kind, side) {
  for (const tool of kind[side]) {
    const why = outcomeForState(t.state(tool));
    if (why) return why;
    if (t.isOff(tool)) return { outcome: "skipped", cls: "switched_off" };
  }
  return kind.usable && !(await kind.usable(t)) ? { outcome: "skipped", cls: "switched_off" } : null;
}

export async function run(accounts) {
  // The first account of each provider stands for it.
  const chosen = accounts.filter((a, i) => accounts.findIndex((b) => b.provider === a.provider) === i);
  for (const [name, kind] of Object.entries(KINDS)) {
    for (const a of chosen) a.area = kind.area;
    try {
      for (const from of chosen) {
        let ref;
        for (const to of chosen.filter((a) => a !== from)) {
          const started = Date.now();
          const note = (outcome, cls = null) => from.run.report.add({ tool: name, provider: `${from.provider}>${to.provider}`, area: kind.area, outcome, cls, ms: Date.now() - started });
          const why = await hindrance(from, kind, "source") ?? await hindrance(to, kind, "target");
          if (why) { note(why.outcome, why.cls); continue; }
          try {
            ref ??= await kind.create(from);
            const before = await kind.read(from, ref);
            await kind.copy(to, before, from.provider);
            if (!same(await kind.read(from, ref), before)) throw new CopyStopped("source_changed");
            note("pass");
          } catch (error) {
            if (error instanceof Stopped) throw error;
            const cls = error instanceof CopyStopped ? error.cls : "unexpected_error";
            note(outcomeOf(cls), cls);
          }
        }
      }
    } finally {
      for (const a of chosen) await a.finish(true);
    }
  }
}
