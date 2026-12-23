import { z } from "zod";
import type { Area } from "./areas";
import type { ToolDef } from "./mail-tools";
import * as google from "./google-sheets";
import * as microsoft from "./outlook-sheets";
import * as zoho from "./zoho-sheets";
import { availableInRegion } from "./zoho-client";

export const SHEETS_SCOPES = {
  read: "https://www.googleapis.com/auth/spreadsheets.readonly",
  edit: "https://www.googleapis.com/auth/spreadsheets",
  export: "https://www.googleapis.com/auth/drive.readonly",
  msRead: "Files.Read", msEdit: "Files.ReadWrite",
  zohoRead: "ZohoSheet.dataAPI.READ", zohoEdit: "ZohoSheet.dataAPI.UPDATE",
} as const;
const account = z.string().min(1);
const id = z.string().regex(/^[A-Za-z0-9_=+!/\-]{1,512}$/);
const name = z.string().min(1).max(255).refine(s => !/[\x00-\x1f]/.test(s));
const cell = z.union([z.string(), z.number().finite(), z.boolean(), z.null()]);
const values = z.array(z.array(cell).min(1)).min(1).max(1000);
const base = { account, workbook_id: id };
const target = { ...base, sheet: name, range: z.string().min(3).max(32) };
const formula = z.boolean().optional().default(false);

export const SHEETS_TOOLS: ToolDef[] = [
  { name: "get_workbook", title: "Get workbook", group: "sheets", scope: SHEETS_SCOPES.read, msScope: SHEETS_SCOPES.msRead, zohoScope: SHEETS_SCOPES.zohoRead, optionalMsScopes: [SHEETS_SCOPES.msEdit], readOnly: true, description: "Get workbook details and sheets.", input: z.object(base), handler: google.getWorkbook, outlook: microsoft.getWorkbook, zoho: zoho.getWorkbook },
  { name: "read_range", title: "Read range", group: "sheets", scope: SHEETS_SCOPES.read, msScope: SHEETS_SCOPES.msEdit, zohoScope: SHEETS_SCOPES.zohoRead, readOnly: true, description: "Read a bounded cell rectangle.", input: z.object(target), handler: google.readRange, outlook: microsoft.readRange, zoho: zoho.readRange },
  { name: "create_workbook", title: "Create workbook", group: "sheets_edit", scope: SHEETS_SCOPES.edit, msScope: SHEETS_SCOPES.msEdit, zohoScope: SHEETS_SCOPES.zohoEdit, description: "Create a blank workbook.", input: z.object({ account, title: name }), handler: google.createWorkbook, outlook: microsoft.createWorkbook, zoho: zoho.createWorkbook },
  { name: "append_rows", title: "Append rows", group: "sheets_edit", scope: SHEETS_SCOPES.edit, msScope: SHEETS_SCOPES.msEdit, zohoScope: SHEETS_SCOPES.zohoEdit, description: "Append rows to a range or Excel table. Zoho requires a sheet and an A1-anchored range of the desired width; it appends after the last used row of the entire sheet and starts in column A. Zoho interprets values as CSV.", input: z.object({ ...base, sheet: name.optional(), range: name, values, formulas: formula, zoho_append_sheet_end: z.boolean().optional().describe("Required true for Zoho: append after the last used row of the entire worksheet, rather than within the supplied range.") }), handler: google.appendRows, outlook: microsoft.appendRows, zoho: zoho.appendRows },
  { name: "write_range", destructive: true, title: "Write range", group: "sheets_replace", scope: SHEETS_SCOPES.edit, msScope: SHEETS_SCOPES.msEdit, zohoScope: SHEETS_SCOPES.zohoEdit, description: "Replace values in one rectangle. Zoho interprets values as CSV.", input: z.object({ ...target, values, formulas: formula }), handler: google.writeRange, outlook: microsoft.writeRange, zoho: zoho.writeRange },
  { name: "export_workbook", title: "Export workbook", group: "sheets", scope: SHEETS_SCOPES.export, msScope: SHEETS_SCOPES.msRead, zohoScope: SHEETS_SCOPES.zohoRead, readOnly: true, description: "Export a bounded workbook copy.", input: z.object({ ...base, format: z.enum(["xlsx", "pdf"]) }), handler: google.exportWorkbook, outlook: microsoft.exportWorkbook, zoho: zoho.exportWorkbook },
];

export const sheets: Area = {
  id: "sheets", label: "Sheets", description: "Read and edit spreadsheets",
  eligible: availableInRegion("sheet"),
  scopes: { google: [SHEETS_SCOPES.read, SHEETS_SCOPES.edit, SHEETS_SCOPES.export], microsoft: [SHEETS_SCOPES.msEdit, SHEETS_SCOPES.msRead], zoho: [SHEETS_SCOPES.zohoRead] },
  services: { sheets_changes: { label: "Zoho sheet changes", description: "Create and change Zoho workbooks", scopes: { google: [], microsoft: [], zoho: [SHEETS_SCOPES.zohoEdit] } } },
  groups: [
    { id: "sheets", label: "Sheets", description: "Read and export workbooks", defaultOn: true },
    { id: "sheets_edit", label: "Sheet changes", description: "Create workbooks and append rows", defaultOn: true },
    { id: "sheets_replace", label: "Replace cells", description: "Replace values in a rectangle", defaultOn: false },
  ], tools: SHEETS_TOOLS,
};
