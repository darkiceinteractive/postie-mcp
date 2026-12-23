import { describe, expect, it, vi } from "vitest";
import { createWorkbook, getWorkbook, readRange, writeRange, appendRows, exportWorkbook } from "../src/zoho-sheets";
import { SHEETS_TOOLS, SHEETS_SCOPES } from "../src/sheets-tools";
import type { ToolCtx } from "../src/mail-tools";

function fake(response: unknown) {
  const request = vi.fn().mockResolvedValue(response);
  return { request, ctx: { alias: "test", zoho: { request } } as unknown as ToolCtx };
}

describe("Zoho Sheet", () => {
  it("lists worksheet IDs without inventing a workbook title", async () => {
    const f = fake({ method: "worksheet.list", status: "success", worksheet_names: [{ worksheet_id: "0#", worksheet_name: "Sheet1" }] });
    expect(await getWorkbook(f.ctx, { workbook_id: "abc" })).toMatchObject({ workbook_id: "abc", title: "", sheets: [{ id: "0#", name: "Sheet1" }] });
    expect(f.request).toHaveBeenCalledWith("sheet", "GET", "/abc", { query: { method: "worksheet.list" }, retryOnThrottle: false });
  });

  it("reconstructs sparse rows in a bounded requested rectangle", async () => {
    const f = fake({ method: "range.content.get", status: "success", range_details: [{ row_index: 2, row_details: [{ column_index: 3, content: "x" }] }, { row_index: 4, row_details: [{ column_index: 4, content: "2" }] }] });
    const result = await readRange(f.ctx, { workbook_id: "abc", sheet: "Sheet1", range: "C2:D4" });
    expect(result.values).toEqual([["x", ""], ["", ""], ["", "2"]]);
    expect(f.request).toHaveBeenCalledWith("sheet", "GET", "/abc", { query: { method: "range.content.get", worksheet_name: "Sheet1", start_row: "2", start_column: "3", end_row: "4", end_column: "4" }, retryOnThrottle: false });
    f.request.mockResolvedValue({ method: "range.content.get", status: "success", range_details: [{ row_index: 99, row_details: [] }] });
    await expect(readRange(f.ctx, { workbook_id: "abc", sheet: "Sheet1", range: "C2:D4" })).rejects.toThrow("outside");
  });

  it("creates once and fails closed on malformed success or provider errors", async () => {
    const f = fake({ status: "success", method: "workbook.create", resource_id: "book1", workbook_name: "New" });
    expect(await createWorkbook(f.ctx, { title: "New" })).toMatchObject({ workbook_id: "book1", outcome: "created" });
    expect(f.request).toHaveBeenCalledWith("sheet", "POST", "/create", { query: { method: "workbook.create" }, form: { workbook_name: "New" }, once: true });
    f.request.mockResolvedValue({ status: "failure", method: "workbook.create", error_code: 1 });
    await expect(createWorkbook(f.ctx, { title: "New" })).rejects.toThrow("did not confirm");
    await expect(getWorkbook(f.ctx, { workbook_id: "../x" })).rejects.toThrow("Invalid Zoho workbook");
    const rows = Object.fromEntries(SHEETS_TOOLS.map(r => [r.name, r]));
    expect(rows.read_range.zohoScope).toBe(SHEETS_SCOPES.zohoRead);
    expect(rows.create_workbook.zohoScope).toBe(SHEETS_SCOPES.zohoEdit);
  });

  it("writes a bounded rectangle, escaping CSV and refusing implicit formulas", async () => {
    const f = fake({ status: "success", method: "worksheet.csvdata.set" });
    const args = { workbook_id: "abc", sheet: "Sheet1", range: "B2:C2", values: [["a,b", 'a"b']], formulas: false };
    expect(await writeRange(f.ctx, args)).toMatchObject({ cells_written: 2, outcome: "written" });
    expect(f.request).toHaveBeenCalledWith("sheet", "POST", "/abc", { query: { method: "worksheet.csvdata.set" }, form: { worksheet_name: "Sheet1", row: "2", column: "2", ignore_empty: "false", data: '"a,b","a""b"' }, once: true });
    f.request.mockClear();
    await expect(writeRange(f.ctx, { ...args, values: [[" =1+1", "x"]] })).rejects.toThrow("formula");
    expect(f.request).not.toHaveBeenCalled();
    await expect(writeRange(f.ctx, { ...args, values: [["a"]] })).rejects.toThrow("exactly");
  });

  it("requires explicit whole-sheet append and validates provider confirmation", async () => {
    const f = fake({ status: "success", method: "worksheet.csvdata.append", sheet_name: "Sheet1", start_row: 9, end_row: 9, start_column: 1, end_column: 2 });
    const args = { workbook_id: "abc", sheet: "Sheet1", range: "A1:B5", values: [["one", "two"]], formulas: false };
    await expect(appendRows(f.ctx, args)).rejects.toThrow("zoho_append_sheet_end=true");
    expect(f.request).not.toHaveBeenCalled();
    expect(await appendRows(f.ctx, { ...args, zoho_append_sheet_end: true })).toMatchObject({ range: "A9:B9", rows_written: 1, outcome: "appended" });
    f.request.mockResolvedValue({ status: "success", method: "worksheet.csvdata.append", sheet_name: "Sheet1", start_row: 9, end_row: 9, start_column: 2, end_column: 3 });
    await expect(appendRows(f.ctx, { ...args, zoho_append_sheet_end: true })).rejects.toThrow("Check the worksheet");
  });

  it("exports with a byte cap and verifies the file signature", async () => {
    const f = fake({ type: "application/pdf", bytes: new TextEncoder().encode("%PDF-1.7").buffer });
    expect(await exportWorkbook(f.ctx, { workbook_id: "abc", format: "pdf" })).toMatchObject({ size: 8, format: "pdf" });
    expect(f.request).toHaveBeenCalledWith("sheet", "GET", "/download/abc", { query: { method: "workbook.download", format: "pdf" }, binary: true, maxBytes: 1_000_000, retryOnThrottle: false });
    f.request.mockResolvedValue({ type: "text/html", bytes: new TextEncoder().encode("not a pdf").buffer });
    await expect(exportWorkbook(f.ctx, { workbook_id: "abc", format: "pdf" })).rejects.toThrow("valid workbook export");
  });
});
