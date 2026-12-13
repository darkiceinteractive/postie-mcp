import { z } from "zod";
import type { Area } from "./areas";
import type { ToolDef } from "./mail-tools";
import * as google from "./google-sheets";
import * as microsoft from "./outlook-sheets";

export const SHEETS_SCOPES = {
  read: "https://www.googleapis.com/auth/spreadsheets.readonly",
  edit: "https://www.googleapis.com/auth/spreadsheets",
  export: "https://www.googleapis.com/auth/drive.readonly",
  msRead: "Files.Read", msEdit: "Files.ReadWrite",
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
  { name: "get_workbook", title: "Get workbook", group: "sheets", scope: SHEETS_SCOPES.read, msScope: SHEETS_SCOPES.msRead, optionalMsScopes: [SHEETS_SCOPES.msEdit], readOnly: true, description: "Get workbook details and sheets.", input: z.object(base), handler: google.getWorkbook, outlook: microsoft.getWorkbook },
  { name: "read_range", title: "Read range", group: "sheets", scope: SHEETS_SCOPES.read, msScope: SHEETS_SCOPES.msEdit, readOnly: true, description: "Read a bounded cell rectangle.", input: z.object(target), handler: google.readRange, outlook: microsoft.readRange },
  { name: "create_workbook", title: "Create workbook", group: "sheets_edit", scope: SHEETS_SCOPES.edit, msScope: SHEETS_SCOPES.msEdit, description: "Create a blank workbook.", input: z.object({ account, title: name }), handler: google.createWorkbook, outlook: microsoft.createWorkbook },
  { name: "append_rows", title: "Append rows", group: "sheets_edit", scope: SHEETS_SCOPES.edit, msScope: SHEETS_SCOPES.msEdit, description: "Append rows to a range or Excel table.", input: z.object({ ...base, sheet: name.optional(), range: name, values, formulas: formula }), handler: google.appendRows, outlook: microsoft.appendRows },
  { name: "write_range", title: "Write range", group: "sheets_replace", scope: SHEETS_SCOPES.edit, msScope: SHEETS_SCOPES.msEdit, description: "Replace values in one rectangle.", input: z.object({ ...target, values, formulas: formula }), handler: google.writeRange, outlook: microsoft.writeRange },
  { name: "export_workbook", title: "Export workbook", group: "sheets", scope: SHEETS_SCOPES.export, msScope: SHEETS_SCOPES.msRead, readOnly: true, description: "Export a bounded workbook copy.", input: z.object({ ...base, format: z.enum(["xlsx", "pdf"]) }), handler: google.exportWorkbook, outlook: microsoft.exportWorkbook },
];

export const sheets: Area = {
  id: "sheets", label: "Sheets", description: "Read and edit spreadsheets",
  scopes: { google: [SHEETS_SCOPES.read, SHEETS_SCOPES.edit, SHEETS_SCOPES.export], microsoft: [SHEETS_SCOPES.msEdit, SHEETS_SCOPES.msRead], zoho: [] },
  groups: [
    { id: "sheets", label: "Sheets", description: "Read and export workbooks", defaultOn: true },
    { id: "sheets_edit", label: "Sheet changes", description: "Create workbooks and append rows", defaultOn: true },
    { id: "sheets_replace", label: "Replace cells", description: "Replace values in a rectangle", defaultOn: false },
  ], tools: SHEETS_TOOLS,
};
