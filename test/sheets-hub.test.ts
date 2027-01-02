import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { http, HttpResponse, type HttpResponseResolver } from "msw";
import { installFake, fake, registerGoogleArea } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { seed, stub } from "./helpers";
import { BASE_SCOPES } from "../src/mail-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { SHEETS_SCOPES } from "../src/sheets-tools";

const requests: { method: string; url: string; body: any }[] = [];
const workbook = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
let driveType = "business";
const route: HttpResponseResolver = async ({ request }) => {
  const url = new URL(request.url);
  const body = request.method === "GET" ? undefined : await request.json().catch(() => null);
  requests.push({ method: request.method, url: request.url, body });
  if (url.hostname === "gapi.test" && url.pathname.startsWith("/v4/")) {
    if (url.pathname.endsWith(":append")) return HttpResponse.json({ updates: { updatedRows: 1, updatedRange: "Sheet1!A3:B3" } });
    if (url.pathname.includes("/values/") && request.method === "PUT") return HttpResponse.json({ updatedCells: 2 });
    if (url.pathname.includes("/values/")) return HttpResponse.json({ values: [["sample", 3]] });
    if (request.method === "POST") return HttpResponse.json({ spreadsheetId: "created" });
    return HttpResponse.json({ spreadsheetId: "book", properties: { title: "Book" }, sheets: [{ properties: { sheetId: 1, title: "Sheet1" } }] });
  }
  if (url.hostname === "gapi.test") {
    if (url.pathname.endsWith("/export")) return new HttpResponse("export");
    return HttpResponse.json({ mimeType: "application/vnd.google-apps.spreadsheet" });
  }
  if (url.hostname === "download.test") return request.method === "PUT" ? HttpResponse.json({ id: "created", name: "Book.xlsx" }, { status: 201 }) : new HttpResponse("export");
  if (url.pathname.endsWith("/drive")) return HttpResponse.json({ driveType });
  if (url.pathname.endsWith("/createUploadSession")) return HttpResponse.json({ uploadUrl: "https://download.test/upload" });
  if (url.pathname.endsWith("/worksheets")) return HttpResponse.json({ value: [{ id: "sheet", name: "Sheet1" }] });
  if (url.pathname.includes("/workbook/")) return HttpResponse.json(request.method === "GET" ? { values: [["sample", 3]] } : {});
  if (url.pathname.endsWith("/content")) return new HttpResponse(null, { status: 302, headers: { location: "https://download.test/file" } });
  return HttpResponse.json({ id: "book", name: "Book.xlsx", file: { mimeType: workbook } });
};

const call = (name: string, args: Record<string, unknown>) => stub().callTool(name, args, "https://example.test");
const base = { workbook_id: "book", sheet: "Sheet1", range: "A1:B1" };

beforeAll(() => {
  registerGoogleArea(http.all("https://gapi.test/*", route), http.all("https://graph.test/v1.0/me/drive*", route), http.all("https://download.test/*", route));
  installFake();
});
beforeEach(async () => { requests.length = 0; driveType = "business"; fake.reset(); msFake.reset(); await reset(); await abortAllDurableObjects(); });

describe("Sheets provider dispatch", () => {
  it("dispatches Google reads and writes through the Hub and checks switches", async () => {
    const acct = await seed("google-sheet@example.test", { scopes: [...BASE_SCOPES, SHEETS_SCOPES.edit, SHEETS_SCOPES.export] });
    const a = { ...base, account: acct.alias };
    const book = { account: acct.alias, workbook_id: base.workbook_id };
    for (const [name, args] of [
      ["get_workbook", book], ["read_range", a], ["create_workbook", { account: acct.alias, title: "Book" }],
      ["append_rows", { ...a, values: [["=1", 2]] }], ["export_workbook", { ...book, format: "pdf" }],
    ] as const) expect((await call(name, args)).ok, name).toBe(true);
    expect((await call("write_range", { ...a, values: [["x", 2]] })).ok).toBe(false);
    await stub().setSwitch(acct.sub, { group: "sheets_replace" }, true);
    expect((await call("write_range", { ...a, values: [["x", 2]] })).ok).toBe(true);
    await stub().setSwitch(acct.sub, { group: "sheets" }, false);
    expect((await call("read_range", a)).ok).toBe(false);
    expect(requests.filter(r => r.url.includes(":append"))).toHaveLength(1);
  });

  it("refuses Files.Read alone before requesting workbook metadata", async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    const acct = await stub().upsertAccount({ sub: "ms:read-sheet", email: "read-sheet@example.test", refreshToken: "msrt-read-sheet@example.test", scopes: [...MS_BASE_SCOPES, "Files.Read"], provider: "microsoft" });
    const result = await call("get_workbook", { account: acct.alias, workbook_id: "book!1" });
    expect(result.ok).toBe(false);
    expect(result.text).toContain("needs_scopes");
    expect(requests).toHaveLength(0);
    expect((await call("read_range", { ...base, account: acct.alias })).ok).toBe(false);
  });

  it("uses Microsoft work endpoints and follows an export redirect", async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    const acct = await stub().upsertAccount({ sub: "ms:work-sheet", email: "work-sheet@example.test", refreshToken: "msrt-work-sheet@example.test", scopes: [...MS_BASE_SCOPES, "Files.ReadWrite"], provider: "microsoft" });
    const a = { ...base, account: acct.alias };
    const book = { account: acct.alias, workbook_id: base.workbook_id };
    for (const [name, args] of [["get_workbook", book], ["read_range", a], ["create_workbook", { account: acct.alias, title: "Book" }], ["append_rows", { ...a, range: "Table1", values: [["x", 2]] }], ["export_workbook", { ...book, format: "xlsx" }]] as const) expect((await call(name, args)).ok, name).toBe(true);
    await stub().setSwitch(acct.sub, { group: "sheets_replace" }, true);
    expect((await call("write_range", { ...a, values: [["x", 2]] })).ok).toBe(true);
    expect(requests.some(r => r.url === "https://download.test/file")).toBe(true);
    driveType = "personal";
    expect((await call("read_range", a)).ok).toBe(false);
  });
});
