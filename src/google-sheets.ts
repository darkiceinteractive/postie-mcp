import type { ToolCtx } from "./mail-tools";
import { ToolError } from "./tool-common";
import { boundedRead, boundedValues, coveredRange, rectangle, validateWrite } from "./sheets-range";
import { SheetBudget, base64, checked, json, readBytes, scalars, validateRows } from "./sheets-common";

const book = (id: string) => `/v4/spreadsheets/${encodeURIComponent(id)}`;
const a1 = (sheet: string, range: string) => `'${sheet.replace(/'/g, "''")}'!${range}`;
async function request(ctx: ToolCtx, budget: SheetBudget, service: "sheets" | "drive", path: string, method = "GET", body?: unknown) {
  budget.take();
  return ctx.gmail.sheetsFetch(service, path, { method, ...(body === undefined ? {} : { headers: { "content-type": "application/json" }, body: JSON.stringify(body) }) });
}

export async function getWorkbook(ctx: ToolCtx, a: any) {
  const b = new SheetBudget();
  const doc = await json(await request(ctx, b, "sheets", `${book(a.workbook_id)}?fields=spreadsheetId,spreadsheetUrl,properties(title),sheets(properties(sheetId,title))`), "Google");
  const items = Array.isArray(doc.sheets) ? doc.sheets : [];
  return { account: ctx.alias, workbook_id: doc.spreadsheetId, title: doc.properties?.title ?? "", ...(doc.spreadsheetUrl ? { web_link: doc.spreadsheetUrl } : {}), sheets: items.slice(0, 100).map((x: any) => ({ id: String(x.properties?.sheetId ?? ""), name: x.properties?.title ?? "" })), ...(items.length > 100 ? { truncated: true } : {}) };
}

export async function readRange(ctx: ToolCtx, a: any) {
  const size = boundedRead(a.range), b = new SheetBudget();
  const doc = await json(await request(ctx, b, "sheets", `${book(a.workbook_id)}/values/${encodeURIComponent(a1(a.sheet, size.range))}?valueRenderOption=UNFORMATTED_VALUE`), "Google");
  const data = boundedValues(scalars(doc.values ?? []), size.rows, size.columns);
  return { account: ctx.alias, workbook_id: a.workbook_id, sheet: a.sheet, range: coveredRange(size.range, data.values.length), values: data.values, row_count: data.values.length, column_count: data.values.length ? size.columns : 0, truncated: size.truncated || data.truncated, untrusted: true };
}

export async function createWorkbook(ctx: ToolCtx, a: any) {
  const doc = await json(await request(ctx, new SheetBudget(), "sheets", "/v4/spreadsheets", "POST", { properties: { title: a.title } }), "Google");
  return { account: ctx.alias, workbook_id: doc.spreadsheetId, title: doc.properties?.title ?? a.title, outcome: "created" };
}

export async function appendRows(ctx: ToolCtx, a: any) {
  validateRows(a.values);
  if (!a.sheet) throw new ToolError("A sheet name is required for a Google append.");
  const size = rectangle(a.range);
  if (a.values[0].length > size.columns) throw new ToolError("Append rows exceed the specified range width.");
  const doc = await json(await request(ctx, new SheetBudget(), "sheets", `${book(a.workbook_id)}/values/${encodeURIComponent(a1(a.sheet, a.range))}:append?valueInputOption=${a.formulas ? "USER_ENTERED" : "RAW"}&insertDataOption=INSERT_ROWS`, "POST", { values: a.values.map((row: any[]) => row.map(v => v === null ? "" : v)) }), "Google");
  return { account: ctx.alias, workbook_id: a.workbook_id, range: doc.updates?.updatedRange ?? a.range, rows_written: doc.updates?.updatedRows ?? a.values.length, outcome: "appended" };
}

export async function writeRange(ctx: ToolCtx, a: any) {
  validateWrite(a.range, a.values);
  const doc = await json(await request(ctx, new SheetBudget(), "sheets", `${book(a.workbook_id)}/values/${encodeURIComponent(a1(a.sheet, a.range))}?valueInputOption=${a.formulas ? "USER_ENTERED" : "RAW"}`, "PUT", { values: a.values.map((row: any[]) => row.map(v => v === null ? "" : v)) }), "Google");
  return { account: ctx.alias, workbook_id: a.workbook_id, sheet: a.sheet, range: doc.updatedRange ?? a.range, cells_written: doc.updatedCells ?? 0, outcome: "written" };
}

export async function exportWorkbook(ctx: ToolCtx, a: any) {
  const b = new SheetBudget(), id = encodeURIComponent(a.workbook_id);
  const meta = await json(await request(ctx, b, "drive", `/drive/v3/files/${id}?fields=id,mimeType,size&supportsAllDrives=true`), "Google");
  if (meta.mimeType !== "application/vnd.google-apps.spreadsheet") throw new ToolError("File is not a Google spreadsheet.");
  const mime = a.format === "pdf" ? "application/pdf" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  const response = await checked(await request(ctx, b, "drive", `/drive/v3/files/${id}/export?mimeType=${encodeURIComponent(mime)}`), "Google");
  const data = await readBytes(response);
  return { account: ctx.alias, workbook_id: a.workbook_id, format: a.format, size: data.data.length, base64: base64(data.data), ...(data.truncated ? { truncated: true } : {}) };
}
