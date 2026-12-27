import { afterEach, describe, expect, it, vi } from "vitest";
import { GraphClient } from "../src/graph";
import { SHEETS_TOOLS } from "../src/sheets-tools";
import type { ToolCtx } from "../src/tools";

type Provider = "google" | "microsoft" | "zoho";
const pairs: [Provider, Provider][] = [["google", "microsoft"], ["google", "zoho"], ["microsoft", "google"], ["microsoft", "zoho"], ["zoho", "google"], ["zoho", "microsoft"]];
const original = [["north", "two"], ["south", "four"]];
const reply = (x: unknown) => Response.json(x);

function fixture(provider: Provider) {
  const books = new Map<string, (string | number | boolean)[][]>([["source", original.map(row => [...row])]]);
  const calls: { method: string; path: string; payload?: unknown }[] = [];
  let failWrite = false;
  let mismatch = false;
  let names = ["Données 2026"];
  const sheetNames = (id: string) => id === "source" ? names : ["Feuille locale"];
  const returnedValues = (id: string) => mismatch && id === "new" && books.get(id)!.length ? [["changed", "two"], ["south", "four"]] : books.get(id);
  const fetchSheets = async (path: string, init: RequestInit = {}) => {
    const method = init.method ?? "GET", payload = init.body ? JSON.parse(String(init.body)) : undefined;
    calls.push({ method, path, payload });
    if (provider === "google") {
      if (path === "/v4/spreadsheets" && method === "POST") { books.set("new", []); return reply({ spreadsheetId: "new", properties: payload.properties }); }
      const id = /\/spreadsheets\/([^/?]+)/.exec(path)?.[1];
      if (!id || !books.has(id)) throw new Error("Unexpected Google workbook request");
      if (method === "PUT") { if (failWrite) return new Response("failed", { status: 503 }); books.set(id, payload.values); return reply({ updatedCells: 4 }); }
      if (!path.includes("/values/")) return reply({ spreadsheetId: id, properties: { title: "Book" }, sheets: sheetNames(id).map((title, i) => ({ properties: { sheetId: i, title } })) });
      if (!decodeURIComponent(path).includes(`'${sheetNames(id)[0]}'`)) throw new Error("Wrong worksheet");
      return reply({ values: returnedValues(id) });
    }
    if (path === "drive?$select=driveType") return reply({ driveType: "business" });
    if (path.includes("createUploadSession")) return reply({ uploadUrl: "https://upload.test/session" });
    const id = /drive\/items\/([^/?]+)/.exec(path)?.[1];
    if (!id || !books.has(id)) throw new Error("Unexpected Microsoft workbook request");
    if (path.includes("/workbook/worksheets?")) return reply({ value: sheetNames(id).map((name, i) => ({ id: String(i), name })) });
    if (!path.includes("/workbook/")) return reply({ id, name: "Book.xlsx", file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" } });
    if (!decodeURIComponent(path).includes(`'${sheetNames(id)[0]}'`)) throw new Error("Wrong worksheet");
    if (method === "PATCH") { if (failWrite) return new Response("failed", { status: 503 }); books.set(id, payload.values); return reply({}); }
    return reply({ values: returnedValues(id) });
  };
  const zohoRequest = async (_service: string, method: string, path: string, options: any) => {
    const operation = options.query.method; calls.push({ method, path, payload: options });
    if (operation === "workbook.create") { books.set("new", []); return { status: "success", method: operation, resource_id: "new" }; }
    const id = path.slice(1); if (!books.has(id)) throw new Error("Unexpected Zoho workbook request");
    if (operation === "worksheet.list") return { status: "success", method: operation, worksheet_names: sheetNames(id).map((name, i) => ({ worksheet_id: String(i), worksheet_name: name })) };
    if ((options.form?.worksheet_name ?? options.query.worksheet_name) !== sheetNames(id)[0]) throw new Error("Wrong worksheet");
    if (operation === "worksheet.csvdata.set") {
      if (failWrite) return { status: "failure", method: operation };
      const data = String(options.form.data).split("\r\n").map((row: string) => row.split(",").map(value => value.slice(1, -1).replace(/""/g, '"')));
      books.set(id, data); return { status: "success", method: operation };
    }
    if (operation !== "range.content.get") throw new Error("Unexpected Zoho operation");
    return { status: "success", method: operation, range_details: returnedValues(id)!.map((row, i) => ({ row_index: i + 1, row_details: row.map((content, j) => ({ column_index: j + 1, content })) })) };
  };
  const ctx = { alias: provider, provider, email: `${provider}@example.test`, callBudget: 36, capabilities: { "Files.ReadWrite": true }, gmail: { sheetsFetch: (_service: string, path: string, init: RequestInit) => fetchSheets(path, init) }, graph: { sheetsFetch: fetchSheets, demoMode: false, env: {}, transfer: GraphClient.prototype.transfer }, zoho: { request: zohoRequest } } as unknown as ToolCtx;
  return { provider, ctx, books, calls, failWrites: () => { failWrite = true; }, mismatchReadback: () => { mismatch = true; }, setNames: (value: string[]) => { names = value; } };
}
async function call(f: ReturnType<typeof fixture>, name: string, args: Record<string, unknown>): Promise<any> {
  const tool = SHEETS_TOOLS.find(t => t.name === name)!;
  const parsed = tool.input.parse({ account: f.provider, ...args });
  const handler = f.provider === "google" ? tool.handler : f.provider === "microsoft" ? tool.outlook : tool.zoho;
  if (!handler) throw new Error("Missing registered handler");
  return handler(f.ctx, parsed);
}
async function copy(source: ReturnType<typeof fixture>, dest: ReturnType<typeof fixture>) {
  const choose = (book: any) => {
    if (book.truncated || !Array.isArray(book.sheets) || !book.sheets.length || book.sheets.some((s: any) => typeof s.name !== "string" || !s.name.trim()) || new Set(book.sheets.map((s: any) => s.name.toLowerCase())).size !== book.sheets.length) throw new Error("Workbook sheets are incomplete or ambiguous");
    return book.sheets[0].name as string;
  };
  const sourceSheet = choose(await call(source, "get_workbook", { workbook_id: "source" }));
  const range = "A1:B2";
  const read = await call(source, "read_range", { workbook_id: "source", sheet: sourceSheet, range });
  if (read.truncated !== false || read.range !== range || !Array.isArray(read.values) || read.values.length !== 2 || read.values.some((row: unknown) => !Array.isArray(row) || row.length !== 2)) throw new Error("Source range is incomplete");
  if (read.values.some((row: unknown[]) => row.some(value => typeof value !== "string" ? dest.provider === "zoho" || !(typeof value === "boolean" || (typeof value === "number" && Number.isFinite(value))) : !value || value.trim() !== value || /^[=+\-@]/.test(value) || /^[\d.]/.test(value) || /^(true|false)$/i.test(value) || /[\r\n,\"]/.test(value)))) throw new Error("Source values are ambiguous or risky");
  const created = await call(dest, "create_workbook", { title: "Transfer" });
  const sheet = choose(await call(dest, "get_workbook", { workbook_id: created.workbook_id }));
  await call(dest, "write_range", { workbook_id: created.workbook_id, sheet, range, values: read.values, formulas: false });
  const check = await call(dest, "read_range", { workbook_id: created.workbook_id, sheet, range });
  if (check.truncated !== false || check.range !== range || JSON.stringify(check.values) !== JSON.stringify(read.values)) throw new Error("Readback mismatch");
  return { read, check, id: created.workbook_id };
}
afterEach(() => vi.unstubAllGlobals());
describe("bounded sheet transfer through registered handlers", () => {
  it.each(pairs)("copies %s to a new %s workbook and reads it back", async (from, to) => {
    const source = fixture(from), dest = fixture(to);
    vi.stubGlobal("fetch", vi.fn(async () => { dest.books.set("new", []); return reply({ id: "new", name: "Transfer.xlsx" }); }));
    const result = await copy(source, dest);
    expect(result.id).toBe("new");
    expect(result.check.values).toEqual(original);
    expect(source.books.get("source")).toEqual(original);
    expect(source.calls.every(x => x.method === "GET")).toBe(true);
    expect(dest.calls.some(x => x.method === (to === "microsoft" ? "PATCH" : to === "google" ? "PUT" : "POST"))).toBe(true);
  });
  it("does not report success or touch the source when destination writing fails", async () => {
    const source = fixture("google"), dest = fixture("zoho"); dest.failWrites();
    await expect(copy(source, dest)).rejects.toThrow();
    expect(source.books.get("source")).toEqual(original);
    expect(dest.books.get("new")).toEqual([]);
  });
  it.each(pairs.filter(([, to]) => to !== "zoho"))("keeps numbers and booleans from %s to %s", async (from, to) => {
    const source = fixture(from), dest = fixture(to);
    const typed = [["total", 17.5], ["approved", false]];
    source.books.set("source", typed);
    vi.stubGlobal("fetch", vi.fn(async () => { dest.books.set("new", []); return reply({ id: "new", name: "Transfer.xlsx" }); }));
    const result = await copy(source, dest);
    expect(result.check.values).toEqual(typed);
    expect(source.books.get("source")).toEqual(typed);
  });
  it("stops before creation when a destination CSV import could change types", async () => {
    const source = fixture("microsoft"), dest = fixture("zoho");
    source.books.set("source", [["quantity", 20], ["valid", true]]);
    await expect(copy(source, dest)).rejects.toThrow(/ambiguous/);
    expect(dest.calls).toHaveLength(0);
  });
  it.each(["google", "microsoft", "zoho"] as const)("refuses incomplete or ambiguous %s workbook metadata before creating a destination", async provider => {
    const source = fixture(provider), dest = fixture("google");
    source.setNames(["Données 2026", "données 2026"]);
    await expect(copy(source, dest)).rejects.toThrow(/ambiguous/);
    source.setNames(Array.from({ length: 101 }, (_, i) => `Tab ${i}`));
    await expect(copy(source, dest)).rejects.toThrow(/incomplete/);
    expect(dest.calls).toHaveLength(0);
    expect(source.books.get("source")).toEqual(original);
  });
  it.each([[["=1+1", "two"], ["south", "four"]], [["north"], ["south", "four"]], [["123", "two"], ["south", "four"]], [["x".repeat(1_000_001), "two"], ["south", "four"]]].map(values => ({ values })))("refuses risky or incomplete source values before creating a destination", async ({ values }) => {
    const source = fixture("google"), dest = fixture("zoho");
    source.books.set("source", values);
    const before = JSON.stringify(values);
    await expect(copy(source, dest)).rejects.toThrow();
    expect(dest.calls).toHaveLength(0);
    expect(JSON.stringify(source.books.get("source"))).toBe(before);
    expect(source.calls.every(x => x.method === "GET")).toBe(true);
  });
  it.each(pairs)("stops without retry when %s to %s readback differs", async (from, to) => {
    const source = fixture(from), dest = fixture(to); dest.mismatchReadback();
    const uploads = vi.fn(async () => { dest.books.set("new", []); return reply({ id: "new", name: "Transfer.xlsx" }); });
    vi.stubGlobal("fetch", uploads);
    await expect(copy(source, dest)).rejects.toThrow("Readback mismatch");
    expect(source.books.get("source")).toEqual(original);
    expect(source.calls.every(x => x.method === "GET")).toBe(true);
    expect([...dest.books.keys()].filter(id => id === "new")).toHaveLength(1);
    expect(dest.calls.filter(x => x.path.includes("createUploadSession") || (x.path === "/v4/spreadsheets" && x.method === "POST") || (x.payload as any)?.query?.method === "workbook.create")).toHaveLength(1);
    expect(uploads).toHaveBeenCalledTimes(to === "microsoft" ? 1 : 0);
  });
});
