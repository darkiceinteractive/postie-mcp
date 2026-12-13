import { providerFetch, validTransferUrl } from "./provider-fetch";
import type { ToolCtx } from "./mail-tools";
import { ToolError } from "./tool-common";
import { boundedRead, boundedValues, coveredRange, validateWrite } from "./sheets-range";
import { SheetBudget, base64, checked, excelValues, json, readBytes, scalars, validateRows } from "./sheets-common";
import { blankWorkbook } from "./sheets-xlsx";

function client(ctx: ToolCtx) { if (!ctx.graph) throw new ToolError("Microsoft Sheets is unavailable."); return ctx.graph; }
const item = (id: string) => `drive/items/${encodeURIComponent(id)}`;
const quoted = (s: string) => encodeURIComponent(s.replace(/'/g, "''"));
const rangePath = (a: any, range: string) => `${item(a.workbook_id)}/workbook/worksheets('${quoted(a.sheet)}')/range(address='${quoted(range)}')`;
async function request(ctx: ToolCtx, budget: SheetBudget, path: string, method = "GET", body?: unknown) {
  budget.take();
  return client(ctx).sheetsFetch(path, { method, ...(body === undefined ? {} : { headers: { "content-type": "application/json" }, body: JSON.stringify(body) }) });
}
async function work(ctx: ToolCtx, b: SheetBudget) {
  const drive = await json(await request(ctx, b, "drive?$select=driveType"), "Microsoft");
  if (drive.driveType !== "business" && drive.driveType !== "documentLibrary") throw new ToolError("Excel workbook operations require work or school storage.");
}
async function metadata(ctx: ToolCtx, b: SheetBudget, id: string) {
  return json(await request(ctx, b, `${item(id)}?$select=id,name,webUrl,file,size`), "Microsoft");
}
function workbookFile(meta: any) {
  if (meta.file?.mimeType !== "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") throw new ToolError("File is not an XLSX workbook.");
}

export async function getWorkbook(ctx: ToolCtx, a: any) {
  const b = new SheetBudget(), meta = await metadata(ctx, b, a.workbook_id);
  workbookFile(meta);
  const drive = await json(await request(ctx, b, "drive?$select=driveType"), "Microsoft");
  let sheets: { id: string; name: string }[] = [], truncated = false;
  if ((drive.driveType === "business" || drive.driveType === "documentLibrary") && ctx.capabilities?.["Files.ReadWrite"]) {
    const data = await json(await request(ctx, b, `${item(a.workbook_id)}/workbook/worksheets?$select=id,name&$top=100`), "Microsoft");
    sheets = (data.value ?? []).slice(0, 100).map((v: any) => ({ id: v.id, name: v.name }));
    truncated = Boolean(data["@odata.nextLink"] || data.value?.length > 100);
  }
  return { account: ctx.alias, workbook_id: meta.id, title: meta.name ?? "", ...(meta.webUrl ? { web_link: meta.webUrl } : {}), sheets, ...(truncated ? { truncated: true } : {}) };
}

export async function readRange(ctx: ToolCtx, a: any) {
  const size = boundedRead(a.range), b = new SheetBudget();
  await work(ctx, b);
  const doc = await json(await request(ctx, b, rangePath(a, size.range)), "Microsoft");
  const data = boundedValues(scalars(doc.values ?? []), size.rows, size.columns);
  return { account: ctx.alias, workbook_id: a.workbook_id, sheet: a.sheet, range: coveredRange(size.range, data.values.length), values: data.values, row_count: data.values.length, column_count: data.values.length ? size.columns : 0, truncated: size.truncated || data.truncated, untrusted: true };
}

export async function createWorkbook(ctx: ToolCtx, a: any) {
  const b = new SheetBudget(); await work(ctx, b);
  if (/[\\/"*:<>?|]/.test(a.title) || a.title.endsWith(".")) throw new ToolError("Workbook title contains characters not supported by OneDrive.");
  const filename = a.title.toLowerCase().endsWith(".xlsx") ? a.title : `${a.title}.xlsx`;
  const session = await json(await request(ctx, b, `drive/root:/${encodeURIComponent(filename)}:/createUploadSession`, "POST", { item: { "@microsoft.graph.conflictBehavior": "fail" } }), "Microsoft");
  let url: URL;
  try { url = new URL(session.uploadUrl); } catch { throw new ToolError("Microsoft returned an invalid upload link."); }
  if (!validTransferUrl(client(ctx).demoMode, url, "upload")) throw new ToolError("Microsoft returned an invalid upload link.");
  const data = blankWorkbook(); b.take();
  const response = await providerFetch({ DEMO_MODE: client(ctx).demoMode ? "1" : undefined }, url, { method: "PUT", headers: { "content-length": String(data.length), "content-range": `bytes 0-${data.length - 1}/${data.length}` }, body: data, redirect: "manual" });
  const created = await json(response, "Microsoft");
  if ((response.status !== 200 && response.status !== 201) || typeof created.id !== "string" || !created.id.trim()) throw new ToolError("Microsoft did not confirm workbook creation. Check the destination before retrying.");
  return { account: ctx.alias, workbook_id: created.id, title: created.name ?? filename, ...(created.webUrl ? { web_link: created.webUrl } : {}), outcome: "created" };
}

export async function appendRows(ctx: ToolCtx, a: any) {
  validateRows(a.values);
  const b = new SheetBudget(); await work(ctx, b);
  await json(await request(ctx, b, `${item(a.workbook_id)}/workbook/tables('${quoted(a.range)}')/rows/add`, "POST", { values: excelValues(a.values, a.formulas) }), "Microsoft");
  return { account: ctx.alias, workbook_id: a.workbook_id, range: a.range, rows_written: a.values.length, outcome: "appended" };
}

export async function writeRange(ctx: ToolCtx, a: any) {
  const size = validateWrite(a.range, a.values), b = new SheetBudget(); await work(ctx, b);
  await json(await request(ctx, b, rangePath(a, a.range), "PATCH", { values: excelValues(a.values, a.formulas) }), "Microsoft");
  return { account: ctx.alias, workbook_id: a.workbook_id, sheet: a.sheet, range: a.range, cells_written: size.cells, outcome: "written" };
}

export async function exportWorkbook(ctx: ToolCtx, a: any) {
  const b = new SheetBudget(), meta = await metadata(ctx, b, a.workbook_id); workbookFile(meta);
  let response = await request(ctx, b, `${item(a.workbook_id)}/content${a.format === "pdf" ? "?format=pdf" : ""}`);
  if (response.status === 302) {
    const location = response.headers.get("location"); await response.body?.cancel();
    let url: URL;
    try { url = new URL(location ?? ""); } catch { throw new ToolError("Microsoft returned an invalid download link."); }
    if (!validTransferUrl(client(ctx).demoMode, url, "download")) throw new ToolError("Microsoft returned an invalid download link.");
    b.take(); response = await providerFetch({ DEMO_MODE: client(ctx).demoMode ? "1" : undefined }, url, { redirect: "manual" });
  }
  const data = await readBytes(await checked(response, "Microsoft"));
  return { account: ctx.alias, workbook_id: a.workbook_id, format: a.format, size: data.data.length, base64: base64(data.data), ...(data.truncated ? { truncated: true } : {}) };
}
