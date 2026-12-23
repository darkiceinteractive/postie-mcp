import type { ToolCtx } from "./mail-tools";
import { ToolError } from "./tool-common";
import { boundedRead, boundedValues, coveredRange, rectangle, validateWrite, MAX_SHEET_BYTES, type Cell } from "./sheets-range";
import { base64, validateRows } from "./sheets-common";
import type { ZohoBinary } from "./zoho-client";

const object = (x: unknown): x is Record<string, any> => !!x && typeof x === "object" && !Array.isArray(x);
const book = (id: unknown) => {
  if (typeof id !== "string" || !/^[A-Za-z0-9_-]{1,256}$/.test(id)) throw new ToolError("Invalid Zoho workbook ID.");
  return `/${encodeURIComponent(id)}`;
};
async function call(ctx: ToolCtx, path: string, method: string, fields: Record<string, string>, write = false): Promise<Record<string, any>> {
  if (!ctx.zoho) throw new ToolError("Zoho Sheet is unavailable.");
  const result = await ctx.zoho.request<unknown>("sheet", write ? "POST" : "GET", path, write ? { query: { method }, form: fields, once: true } : { query: { method, ...fields }, retryOnThrottle: false });
  if (!object(result) || result.status !== "success" || result.method !== method || result.error_code !== undefined) throw new ToolError(`Zoho Sheet did not confirm ${method}.`);
  return result;
}
const col = (letters: string) => [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
function indices(range: string) {
  const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range)!;
  return { start_row: Number(m[2]), start_column: col(m[1]), end_row: Number(m[4]), end_column: col(m[3]) };
}

export async function getWorkbook(ctx: ToolCtx, a: any) {
  const result = await call(ctx, book(a.workbook_id), "worksheet.list", {});
  if (!Array.isArray(result.worksheet_names) || result.worksheet_names.some((v: unknown) => !object(v) || typeof v.worksheet_id !== "string" || typeof v.worksheet_name !== "string")) throw new ToolError("Zoho Sheet returned invalid worksheet details.");
  return { account: ctx.alias, workbook_id: a.workbook_id, title: "", sheets: result.worksheet_names.slice(0, 100).map((v: any) => ({ id: v.worksheet_id, name: v.worksheet_name })), ...(result.worksheet_names.length > 100 ? { truncated: true } : {}), note: "Zoho Sheet worksheet listing does not return the workbook title." };
}

export async function readRange(ctx: ToolCtx, a: any) {
  const size = boundedRead(a.range), idx = indices(size.range);
  const result = await call(ctx, book(a.workbook_id), "range.content.get", { worksheet_name: a.sheet, ...Object.fromEntries(Object.entries(idx).map(([k, v]) => [k, String(v)])) });
  if (!Array.isArray(result.range_details)) throw new ToolError("Zoho Sheet returned an invalid range.");
  const rows: Cell[][] = Array.from({ length: size.rows }, () => Array<Cell>(size.columns).fill(""));
  const seen = new Set<string>();
  for (const row of result.range_details) {
    if (!object(row) || !Number.isSafeInteger(row.row_index) || row.row_index < idx.start_row || row.row_index > idx.end_row || !Array.isArray(row.row_details)) throw new ToolError("Zoho Sheet returned a cell outside the requested range.");
    for (const cell of row.row_details) {
      if (!object(cell) || !Number.isSafeInteger(cell.column_index) || cell.column_index < idx.start_column || cell.column_index > idx.end_column || (typeof cell.content !== "string" && typeof cell.content !== "number" && typeof cell.content !== "boolean" && cell.content !== null) || (typeof cell.content === "number" && !Number.isFinite(cell.content))) throw new ToolError("Zoho Sheet returned invalid cell content.");
      const key = `${row.row_index}:${cell.column_index}`;
      if (seen.has(key)) throw new ToolError("Zoho Sheet returned a duplicate cell.");
      seen.add(key);
      rows[row.row_index - idx.start_row][cell.column_index - idx.start_column] = cell.content;
    }
  }
  const data = boundedValues(rows, size.rows, size.columns);
  return { account: ctx.alias, workbook_id: a.workbook_id, sheet: a.sheet, range: coveredRange(size.range, data.values.length), values: data.values, row_count: data.values.length, column_count: data.values.length ? size.columns : 0, truncated: size.truncated || data.truncated, untrusted: true };
}

export async function createWorkbook(ctx: ToolCtx, a: any) {
  const result = await call(ctx, "/create", "workbook.create", { workbook_name: a.title }, true);
  book(result.resource_id);
  return { account: ctx.alias, workbook_id: result.resource_id, title: typeof result.workbook_name === "string" ? result.workbook_name : a.title, outcome: "created" };
}

function csv(values: Cell[][], formulas: boolean): string {
  return values.map(row => row.map(value => {
    if (!formulas && typeof value === "string" && /^\s*[=+\-@]/.test(value)) throw new ToolError("Zoho CSV may interpret this text as a formula. Set formulas=true only if formula interpretation is intended.");
    const text = value === null ? "" : String(value);
    return `"${text.replace(/"/g, '""')}"`;
  }).join(",")).join("\r\n");
}

export async function writeRange(ctx: ToolCtx, a: any) {
  const size = validateWrite(a.range, a.values);
  const idx = indices(boundedRead(a.range).range);
  const data = csv(a.values, a.formulas);
  await call(ctx, book(a.workbook_id), "worksheet.csvdata.set", { worksheet_name: a.sheet, row: String(idx.start_row), column: String(idx.start_column), ignore_empty: "false", data }, true);
  return { account: ctx.alias, workbook_id: a.workbook_id, sheet: a.sheet, range: a.range, cells_written: size.cells, outcome: "written", note: "Zoho interprets values as CSV." };
}

export async function appendRows(ctx: ToolCtx, a: any) {
  validateRows(a.values);
  if (!a.sheet) throw new ToolError("A sheet name is required for a Zoho append.");
  if (a.zoho_append_sheet_end !== true) throw new ToolError("Set zoho_append_sheet_end=true to append after the last used row of the entire worksheet.");
  const size = rectangle(a.range);
  if (!/^\$?A\$?1:/i.test(a.range) || a.values[0].length !== size.columns) throw new ToolError("Zoho appends to the entire worksheet from column A. Give an A1-anchored range matching the row width.");
  const data = csv(a.values, a.formulas);
  const result = await call(ctx, book(a.workbook_id), "worksheet.csvdata.append", { worksheet_name: a.sheet, data }, true);
  if (result.sheet_name !== a.sheet || !Number.isSafeInteger(result.start_row) || result.start_row < 1 || result.start_column !== 1 || result.end_row !== result.start_row + a.values.length - 1 || result.end_column !== size.columns) throw new ToolError("Zoho did not confirm the appended rows. Check the worksheet before trying again.");
  const range = `A${result.start_row}:${/:\$?([A-Z]+)/i.exec(a.range)![1].toUpperCase()}${result.end_row}`;
  return { account: ctx.alias, workbook_id: a.workbook_id, range, rows_written: a.values.length, outcome: "appended", note: `Zoho appended after the worksheet's last used row, beginning at row ${result.start_row}, and interpreted values as CSV.` };
}

export async function exportWorkbook(ctx: ToolCtx, a: any) {
  if (!ctx.zoho) throw new ToolError("Zoho Sheet is unavailable.");
  const path = `/download${book(a.workbook_id)}`;
  const result = await ctx.zoho.request<ZohoBinary>("sheet", "GET", path, { query: { method: "workbook.download", format: a.format }, binary: true, maxBytes: MAX_SHEET_BYTES, retryOnThrottle: false });
  if (!result || !(result.bytes instanceof ArrayBuffer)) throw new ToolError("Zoho Sheet returned invalid workbook content.");
  const bytes = new Uint8Array(result.bytes);
  const valid = a.format === "pdf" ? bytes.length >= 5 && new TextDecoder().decode(bytes.subarray(0, 5)) === "%PDF-" : bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
  if (!valid) throw new ToolError("Zoho Sheet did not return a valid workbook export.");
  return { account: ctx.alias, workbook_id: a.workbook_id, format: a.format, size: bytes.length, base64: base64(bytes) };
}
