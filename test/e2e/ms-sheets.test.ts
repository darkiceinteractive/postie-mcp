import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { microsoftJourney } from "./microsoft";

let values: any[][] = [["sample", 3]];
const writes: any[] = [];
const route = http.all("https://graph.test/v1.0/me/drive*", async ({ request }) => {
  const url = new URL(request.url);
  if (url.pathname.endsWith("/drive")) return HttpResponse.json({ driveType: "business" });
  if (url.pathname.endsWith("/createUploadSession")) {
    writes.push({ session: await request.json() }); return HttpResponse.json({ uploadUrl: "https://download.test/upload" });
  }
  if (url.pathname.endsWith("/worksheets")) return HttpResponse.json({ value: [{ id: "sheet", name: "Sheet1" }] });
  if (url.pathname.endsWith("/content")) return new HttpResponse("export");
  if (url.pathname.includes("/workbook/")) {
    if (request.method === "GET") return HttpResponse.json({ values });
    const body: any = await request.json(); writes.push({ method: request.method, body });
    if (request.method === "POST") values.push(...body.values); else values = body.values;
    return HttpResponse.json({});
  }
  return HttpResponse.json({ id: "book", name: "Book.xlsx", file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" } });
});
const upload = http.put("https://download.test/upload", async ({ request }) => {
  writes.push({ uploadBytes: (await request.arrayBuffer()).byteLength, auth: request.headers.get("authorization") });
  return HttpResponse.json({ id: "created", name: "New.xlsx" }, { status: 201 });
});

microsoftJourney("sheets", async ({ call, account }) => {
  values = [["sample", 3]]; writes.length = 0;
  const book = { account, workbook_id: "book" };
  const base = { ...book, sheet: "Sheet1", range: "A1:B2" };
  expect(await call("get_workbook", book)).toMatchObject({ workbook_id: "book", title: "Book.xlsx", sheets: [{ id: "sheet", name: "Sheet1" }] });
  expect((await call("read_range", base)).values).toEqual([["sample", 3], ["", ""]]);
  expect(await call("create_workbook", { account, title: "New" })).toMatchObject({ workbook_id: "created", outcome: "created" });
  expect(writes).toEqual(expect.arrayContaining([expect.objectContaining({ session: { item: { "@microsoft.graph.conflictBehavior": "fail" } } }), expect.objectContaining({ uploadBytes: expect.any(Number), auth: null })]));
  expect(await call("append_rows", { ...base, range: "Table1", values: [["next", 4]] })).toMatchObject({ rows_written: 1, outcome: "appended" });
  expect((await call("read_range", base)).values).toEqual([["sample", 3], ["next", 4]]);
  expect(await call("write_range", { ...base, range: "A1:B1", values: [["changed", 5]] })).toMatchObject({ cells_written: 2, outcome: "written" });
  expect(writes.at(-1)).toEqual({ method: "PATCH", body: { values: [["changed", 5]] } });
  expect((await call("read_range", base)).values).toEqual([["changed", 5], ["", ""]]);
  expect(await call("export_workbook", { account, workbook_id: "book", format: "xlsx" })).toMatchObject({ format: "xlsx", size: 6, base64: "ZXhwb3J0" });
}, () => registerGoogleArea(route, upload));
