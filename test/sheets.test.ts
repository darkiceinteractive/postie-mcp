import { reset, abortAllDurableObjects } from "cloudflare:test";
import { afterEach, describe, expect, it, vi } from "vitest";
import { GraphClient } from "../src/graph";
import type { ToolCtx } from "../src/mail-tools";
import * as google from "../src/google-sheets";
import * as microsoft from "../src/outlook-sheets";
import { SheetBudget } from "../src/sheets-common";
import { SHEETS_SCOPES, SHEETS_TOOLS } from "../src/sheets-tools";
import { PROVIDERS } from "../src/providers";
import { blankWorkbook } from "../src/sheets-xlsx";
import { seed, stub } from "./helpers";
import { BASE_SCOPES } from "../src/mail-tools";

const args = { account: "sample", workbook_id: "book1", sheet: "Sheet1", range: "A1:B2" };
const values = [["=1+1", 4], [true, null]];
const xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const reply = (value: unknown, status = 200) => new Response(JSON.stringify(value), { status, headers: { "content-type": "application/json" } });
const fake = (responses: Response[]) => {
  const calls: { path: string; init: RequestInit }[] = [];
  const request = async (path: string, init: RequestInit = {}) => { calls.push({ path, init }); const response = responses.shift(); if (!response) throw new Error("Unexpected provider request"); return response; };
  const ctx = { alias: "sample", capabilities: { "Files.ReadWrite": true }, gmail: { sheetsFetch: (_service: string, path: string, init: RequestInit) => request(path, init) }, graph: { sheetsFetch: request, env: {}, transfer: GraphClient.prototype.transfer } } as unknown as ToolCtx;
  return { ctx, calls };
};
const work = () => reply({ driveType: "business" });
const metadata = () => reply({ id: "book1", name: "Book.xlsx", file: { mimeType: xlsx } });
afterEach(() => vi.unstubAllGlobals());

describe("Sheets tools", () => {
  it("registers six tools and their distinct switches and grants", () => {
    expect(SHEETS_TOOLS.map(t => t.name)).toEqual(["get_workbook", "read_range", "create_workbook", "append_rows", "write_range", "export_workbook"]);
    expect(SHEETS_TOOLS.find(t => t.name === "write_range")?.group).toBe("sheets_replace");
    expect(PROVIDERS.google.hasScope([SHEETS_SCOPES.edit], SHEETS_SCOPES.read)).toBe(true);
    expect(PROVIDERS.google.hasScope([SHEETS_SCOPES.read], SHEETS_SCOPES.edit)).toBe(false);
    expect(SHEETS_TOOLS.every(t => t.outlook)).toBe(true);
  });

  it("gets Google metadata and bounded range", async () => {
    const f = fake([reply({ spreadsheetId: "book1", properties: { title: "Book" }, sheets: [{ properties: { sheetId: 1, title: "Sheet1" } }] }), reply({ values })]);
    expect(await google.getWorkbook(f.ctx, args)).toMatchObject({ workbook_id: "book1", sheets: [{ id: "1", name: "Sheet1" }] });
    const data = await google.readRange(f.ctx, { ...args, range: "A1:B900" });
    expect(data).toMatchObject({ range: "A1:B500", truncated: true, row_count: 500, column_count: 2 });
    expect(data.values.slice(0, 2)).toEqual([["=1+1", 4], [true, ""]]);
    expect(data.values[499]).toEqual(["", ""]);
  });

  it("creates, appends and writes Google values literally by default", async () => {
    const f = fake([reply({ spreadsheetId: "new" }), reply({ updates: { updatedRows: 2 } }), reply({ updatedCells: 4 })]);
    expect(await google.createWorkbook(f.ctx, { title: "Book" })).toMatchObject({ workbook_id: "new" });
    await google.appendRows(f.ctx, { ...args, values });
    await google.writeRange(f.ctx, { ...args, values });
    expect(f.calls[1].path).toContain("valueInputOption=RAW");
    expect(f.calls[1].path).toContain("insertDataOption=INSERT_ROWS");
    expect(f.calls[2].path).toContain("valueInputOption=RAW");
    expect(JSON.parse(String(f.calls[2].init.body)).values).toEqual([["=1+1", 4], [true, ""]]);
  });

  it("exports only a Google spreadsheet and bounds its bytes", async () => {
    const f = fake([reply({ mimeType: "application/vnd.google-apps.spreadsheet" }), new Response("x".repeat(1_000_001))]);
    expect(await google.exportWorkbook(f.ctx, { ...args, format: "pdf" })).toMatchObject({ size: 1_000_000, truncated: true });
    const bad = fake([reply({ mimeType: "text/plain" })]);
    await expect(google.exportWorkbook(bad.ctx, { ...args, format: "pdf" })).rejects.toThrow("not a Google spreadsheet");
    expect(bad.calls).toHaveLength(1);
  });

  it("gets Microsoft metadata and reads work ranges", async () => {
    const f = fake([metadata(), work(), reply({ value: [{ id: "s1", name: "Sheet1" }] }), work(), reply({ values })]);
    expect(await microsoft.getWorkbook(f.ctx, args)).toMatchObject({ sheets: [{ id: "s1", name: "Sheet1" }] });
    expect(await microsoft.readRange(f.ctx, args)).toMatchObject({ range: "A1:B2", values: [["=1+1", 4], [true, ""]] });
  });

  it("creates a workbook through a conflict-fail upload session", async () => {
    const f = fake([reply({ uploadUrl: "https://upload.test/session" })]);
    const upload = vi.fn(async () => reply({ id: "new", name: "Book.xlsx" })); vi.stubGlobal("fetch", upload);
    expect(await microsoft.createWorkbook(f.ctx, { title: "Book" })).toMatchObject({ workbook_id: "new" });
    expect(JSON.parse(String(f.calls[0].init.body)).item["@microsoft.graph.conflictBehavior"]).toBe("fail");
    expect(f.calls).toHaveLength(1);
    expect(blankWorkbook().slice(0, 4)).toEqual(new Uint8Array([80, 75, 3, 4]));
    expect(upload).toHaveBeenCalledOnce();
  });

  it("does not claim creation when an upload response lacks an id", async () => {
    const f = fake([reply({ uploadUrl: "https://upload.test/session" })]);
    vi.stubGlobal("fetch", vi.fn(async () => reply({ name: "Book.xlsx" }, 201)));
    await expect(microsoft.createWorkbook(f.ctx, { title: "Book" })).rejects.toThrow("Check the destination before retrying");
  });

  it("rejects append rows wider than the Google target before making a request", async () => {
    const f = fake([]);
    await expect(google.appendRows(f.ctx, { ...args, range: "A1:A2", values })).rejects.toThrow("range width");
    expect(f.calls).toHaveLength(0);
  });

  it.each(["google", "microsoft"] as const)("reports only complete rows that fit the byte limit for %s", async provider => {
    const partial = [["first"], ["x".repeat(1_000_000)]];
    const f = fake(provider === "google" ? [reply({ values: partial })] : [work(), reply({ values: partial })]);
    const a = { ...args, range: "C5:C6" };
    const result = provider === "google" ? await google.readRange(f.ctx, a) : await microsoft.readRange(f.ctx, a);
    expect(result).toMatchObject({ range: "C5:C5", values: [["first"]], row_count: 1, column_count: 1, truncated: true });
    const empty = fake(provider === "google" ? [reply({ values: [["x".repeat(1_000_000)]] })] : [work(), reply({ values: [["x".repeat(1_000_000)]] })]);
    const result2 = provider === "google" ? await google.readRange(empty.ctx, a) : await microsoft.readRange(empty.ctx, a);
    expect(result2).toMatchObject({ range: "", values: [], row_count: 0, column_count: 0, truncated: true });
  });

  it("appends once and writes literals within the requested rectangle", async () => {
    const f = fake([work(), reply({}), work(), reply({})]);
    await microsoft.appendRows(f.ctx, { ...args, range: "Table1", values });
    await microsoft.writeRange(f.ctx, { ...args, values });
    expect(f.calls.filter(c => c.path.includes("rows/add"))).toHaveLength(1);
    expect(JSON.parse(String(f.calls[3].init.body)).values).toEqual([["'=1+1", 4], [true, ""]]);
    expect(f.calls[3].path).toContain("A1%3AB2");
  });

  it("appends after a Microsoft table's existing rows and names that table as the range", async () => {
    // Graph answers rows/add with the new row's zero-based table index, not a cell address.
    const f = fake([work(), reply({ index: 3, values })]);
    expect(await microsoft.appendRows(f.ctx, { ...args, range: "Table1", values })).toMatchObject({ range: "Table1", rows_written: 2 });
    expect(f.calls[1].path).toBe("drive/items/book1/workbook/tables('Table1')/rows/add");
    expect(f.calls[1].init.method).toBe("POST");
    expect(JSON.parse(String(f.calls[1].init.body))).toEqual({ values: [["'=1+1", 4], [true, ""]] });
  });

  it("exports a Microsoft file and refuses a mismatched type before download", async () => {
    const f = fake([metadata(), new Response("binary")]);
    expect(await microsoft.exportWorkbook(f.ctx, { ...args, format: "xlsx" })).toMatchObject({ size: 6 });
    const bad = fake([reply({ file: { mimeType: "text/plain" } })]);
    await expect(microsoft.exportWorkbook(bad.ctx, { ...args, format: "xlsx" })).rejects.toThrow("not an XLSX");
    expect(bad.calls).toHaveLength(1);
  });

  it("rejects personal Excel range access, oversized writes and provider errors", async () => {
    const personal = fake([reply({ driveType: "personal" })]);
    await expect(microsoft.readRange(personal.ctx, args)).rejects.toThrow("work or school");
    const f = fake([]);
    await expect(google.writeRange(f.ctx, { ...args, range: "A1:A1001", values: [] })).rejects.toThrow("limit");
    expect(f.calls).toHaveLength(0);
    const error = fake([reply({}, 503)]);
    await expect(google.appendRows(error.ctx, { ...args, values })).rejects.toThrow("503");
    expect(error.calls).toHaveLength(1);
  });

  it("enforces the request budget", () => {
    const b = new SheetBudget(); for (let i = 0; i < 35; i++) b.take();
    expect(() => b.take()).toThrow("budget exceeded");
  });
});

describe("Sheets Hub gates", () => {
  it("refuses the replace group until enabled and refuses missing edit permission", async () => {
    await reset(); await abortAllDurableObjects();
    const account = await seed("sheets@example.test", { scopes: [...BASE_SCOPES, SHEETS_SCOPES.read] });
    const call = () => stub().callTool("write_range", { ...args, account: "sheets", values }, "https://example.test");
    const disabled = await call();
    expect(disabled.ok).toBe(false);
    expect(disabled.text).toMatch(/switched off/);
    await stub().setSwitch(account.sub, { group: "sheets_replace" }, true);
    const missing = await call();
    expect(missing.ok).toBe(false);
    expect(missing.text).toMatch(/scope/i);
  });
});
