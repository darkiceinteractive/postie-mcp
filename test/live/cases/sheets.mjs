import { cells, same } from "../lib.mjs";
import { fileUndo } from "./files.mjs";

export const area = "sheets";
export const tools = ["create_workbook", "get_workbook", "read_range", "write_range", "export_workbook"];

export const RANGE = "A1:B2";
export const ROWS = [["apples", 7], ["pears", 12]];
export const workbookUndo = (d) => fileUndo(d.workbook_id);

/** The first sheet's name. Personal Microsoft storage lists none, and there every cell tool answers "unsupported". */
export const firstSheet = (workbook) => workbook?.sheets?.[0]?.name || "Sheet1";

/** The tool and arguments that put `rows` into a new workbook with the switches as they are, or null. */
export function writer(t, workbook_id, sheet, values) {
  if (t.can("write_range")) return ["write_range", { workbook_id, sheet, range: RANGE, values }];
  // Appending on Microsoft needs an Excel table, which a new workbook does not have.
  if (!t.can("append_rows") || t.provider === "microsoft") return null;
  return ["append_rows", { workbook_id, sheet, range: RANGE, values, ...(t.provider === "zoho" ? { zoho_append_sheet_end: true } : {}) }];
}

/** Where to read the rows back. A Zoho append lands after the last used row, which in an empty sheet is row 2, and says where. */
export const writtenRange = (t, tool, d) => (t.provider === "zoho" && tool === "append_rows" && typeof d.range === "string" ? d.range : RANGE);

export async function run(t) {
  if (!t.can("create_workbook")) return;
  if (!t.can("trash_file")) return t.note("create_workbook", "skipped", "no_cleanup");
  const made = await t.step("create_workbook", { title: `${t.prefix} workbook` }, { undo: workbookUndo, check: (d) => !!d.workbook_id });
  if (!made) return;
  const id = made.workbook_id;
  const sheet = firstSheet(await t.step("get_workbook", { workbook_id: id }, { tries: 4, check: (d) => d.workbook_id === id }));
  const read = { workbook_id: id, sheet, range: RANGE };
  const holds = (rows) => (d) => same(cells(d.values), cells(rows));

  if (t.isOff("write_range")) {
    const untouched = async () => {
      if (!t.can("read_range")) return true;
      const { ok, cls } = await t.attempt("read_range", read, { tries: 3, check: holds([]) });
      // Where cells cannot be read at all, as in personal Microsoft storage, there is nothing to compare.
      if (cls === "unsupported") t.note("read_range", "unsupported", cls);
      return ok || cls === "unsupported";
    };
    await t.refused("write_range", { ...read, values: ROWS }, { verify: untouched });
  }
  const write = writer(t, id, sheet, ROWS);
  const written = write && await t.step(...write);
  if (written) await t.step("read_range", { ...read, range: writtenRange(t, write[0], written) }, { tries: 4, check: holds(ROWS) });
  // An xlsx file is a zip, so its base64 starts with the zip signature.
  await t.step("export_workbook", { workbook_id: id, format: "xlsx" }, { tries: 3, check: (d) => d.base64.startsWith("UEsDB") });
  await t.undo(id);
}
