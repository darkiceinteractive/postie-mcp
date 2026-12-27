import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { journey } from "./connector";

let values: any[][] = [["sample", 3]];
const writes: any[] = [];
const route = http.all("https://gapi.test/*", async ({ request }) => {
  const url = new URL(request.url);
  if (url.pathname.endsWith("/export")) return new HttpResponse("export");
  if (url.pathname.startsWith("/drive/")) return HttpResponse.json({ mimeType: "application/vnd.google-apps.spreadsheet" });
  if (request.method === "POST" && url.pathname === "/v4/spreadsheets") {
    writes.push(await request.json()); return HttpResponse.json({ spreadsheetId: "created" });
  }
  if (request.method === "POST" || request.method === "PUT") {
    const body: any = await request.json(); writes.push({ method: request.method, query: url.search, ...body });
    if (request.method === "POST") { values.push(...body.values); return HttpResponse.json({ updates: { updatedRows: body.values.length, updatedRange: "Sheet1!A2:B2" } }); }
    values = body.values; return HttpResponse.json({ updatedCells: 2, updatedRange: "Sheet1!A1:B1" });
  }
  if (url.pathname.includes("/values/")) return HttpResponse.json({ values });
  return HttpResponse.json({ spreadsheetId: "book", properties: { title: "Book" }, sheets: [{ properties: { sheetId: 1, title: "Sheet1" } }] });
});

journey("sheets", async ({ call, account }) => {
  values = [["sample", 3]]; writes.length = 0;
  const book = { account, workbook_id: "book" };
  const base = { ...book, sheet: "Sheet1", range: "A1:B2" };
  expect(await call("get_workbook", book)).toMatchObject({ workbook_id: "book", title: "Book", sheets: [{ id: "1", name: "Sheet1" }] });
  expect((await call("read_range", base)).values).toEqual([["sample", 3], ["", ""]]);
  expect(await call("create_workbook", { account, title: "New" })).toMatchObject({ workbook_id: "created", outcome: "created" });
  expect(writes.at(-1)).toEqual({ properties: { title: "New" } });
  expect(await call("append_rows", { ...base, values: [["next", 4]] })).toMatchObject({ rows_written: 1, outcome: "appended" });
  expect((await call("read_range", base)).values).toEqual([["sample", 3], ["next", 4]]);
  expect(await call("write_range", { ...base, range: "A1:B1", values: [["changed", 5]] })).toMatchObject({ cells_written: 2, outcome: "written" });
  expect(writes.at(-1)).toMatchObject({ method: "PUT", values: [["changed", 5]] });
  expect((await call("read_range", base)).values).toEqual([["changed", 5], ["", ""]]);
  expect(await call("export_workbook", { account, workbook_id: "book", format: "pdf" })).toMatchObject({ format: "pdf", size: 6, base64: "ZXhwb3J0" });
}, () => registerGoogleArea(route));
