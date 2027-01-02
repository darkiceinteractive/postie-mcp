import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { GraphClient } from "../src/graph";
import { fakeOrigin } from "../src/demo-origins";
import { CONTENT_LIMIT, encoded } from "../src/docs-transport";
import type { Env } from "../src/env";
import type { TokenCache } from "../src/gmail";
import * as docs from "../src/google-docs";
import * as sheets from "../src/google-sheets";
import { GoogleSlidesClient } from "../src/google-slides";
import { slideText, wordText } from "../src/office-read";
import { officeTemplate } from "../src/office-templates";
import { appendWordText, replaceOfficeText } from "../src/office-text-edit";
import { parseOfficeXml } from "../src/office-xml";
import { downloadedZip, OfficeZip } from "../src/office-zip";
import * as word from "../src/outlook-docs";
import * as excel from "../src/outlook-sheets";
import * as powerpoint from "../src/outlook-slides";
import { blankWorkbook } from "../src/sheets-xlsx";
import type { ToolCtx } from "../src/tools";
import * as zoho from "../src/zoho-sheets";

const doc = { document_id: "notes" };
const range = { workbook_id: "book", sheet: "May's", range: "A1:B1" };
const link = "https://example.test/view";
const pdf = "%PDF-1.7";

function queue(...responses: unknown[]) {
  return vi.fn(async (..._args: unknown[]) => {
    if (!responses.length) throw new Error("Unexpected provider request");
    return responses.shift();
  });
}

function fixture(...responses: unknown[]) {
  const request = queue(...responses);
  const ctx = {
    alias: "sample", callBudget: 12, capabilities: { "Files.ReadWrite": true },
    gmail: { googleApiFetch: request, sheetsFetch: request },
    graph: { graphFetch: request, sheetsFetch: request, downloadMetadata: request, download: request, request, demoMode: true, env: { DEMO_MODE: "1" }, transfer: GraphClient.prototype.transfer },
    zoho: { request },
  } as unknown as ToolCtx;
  return { ctx, request };
}

function body(request: ReturnType<typeof queue>, call: number, arg: number) {
  return JSON.parse((request.mock.calls[call][arg] as RequestInit).body as string);
}

beforeEach(() => { vi.stubGlobal("fetch", queue()); });
afterEach(() => vi.unstubAllGlobals());

describe("Google Docs tabs and writes", () => {
  const paragraph = (content: string) => ({ paragraph: { elements: [{ textRun: { content } }] } });
  const tab = (content: unknown[], extra = {}) => ({
    tabProperties: { tabId: "selected" }, documentTab: { body: { content }, ...extra },
  });
  const document = (content: unknown[], extra = {}) => Response.json({
    documentId: "notes", revisionId: "r1", tabs: [tab(content, extra)],
  });
  const replace = { ...doc, revision: "r1", match: "May", replacement: "June", expected_count: 1 };

  it("reads only the requested child tab, including its contents list and table cells", async () => {
    const child = tab([
      { sectionBreak: {} }, { tableOfContents: { content: [paragraph("Index\n")] } },
      { table: { tableRows: [{ tableCells: [{ content: [paragraph("Notes")] }, {}] }, {}] } },
      { paragraph: {} }, { table: {} },
    ]);
    const { ctx } = fixture(Response.json({ documentId: "notes", tabs: [
      { ...tab([paragraph("Other")]), tabProperties: { tabId: "main" }, childTabs: [child] },
    ] }));
    const result = await docs.readDocument(ctx, { ...doc, tab_id: "selected" });
    expect(result).toMatchObject({ tab_id: "selected", title: "", text: expect.stringContaining("Index\nNotes") });
    expect(result.text).not.toContain("Other");
  });

  it("reports a missing tab without falling back to a different one", async () => {
    await expect(docs.readDocument(fixture(document([])).ctx, { ...doc, tab_id: "gone" })).rejects.toThrow(/tab not found/);
  });

  it("refuses to silently omit an unknown kind of block", async () => {
    await expect(docs.readDocument(fixture(document([{ richLink: {} }])).ctx, doc)).rejects.toThrow(/unsupported rich element/);
  });

  const items = (...elements: unknown[]) => ({ paragraph: { elements } });
  const run = (content: string) => ({ textRun: { content } });

  it("shows each item that is not text as a short placeholder, in table cells too", async () => {
    const kinds = ["inlineObjectElement", "person", "richLink", "dateElement", "footnoteReference", "horizontalRule", "pageBreak", "somethingNew"];
    const { ctx } = fixture(document([
      items(run("Start "), ...kinds.map(kind => ({ [kind]: {} })), run("\n")),
      { table: { tableRows: [{ tableCells: [{ content: [items({ inlineObjectElement: {} })] }] }] } },
    ]));
    const result = await docs.readDocument(ctx, doc);
    expect(result.text).toContain("Start [image][person][link][date][footnote][horizontal rule][page break][item]\n[image]");
    expect(result.note).toContain("placeholders");
  });

  it("replaces text beside an image, never counting the placeholder, and refuses text that runs across one", async () => {
    const content = [items(run("May "), { inlineObjectElement: {} }, run("image of May\n"))];
    const { ctx, request } = fixture(document(content), Response.json({}), document(content), document(content));
    expect(await docs.replaceText(ctx, { ...replace, expected_count: 2 })).toMatchObject({ replaced: 2 });
    await expect(docs.replaceText(ctx, { ...replace, match: "image" , expected_count: 2 })).rejects.toThrow("found 1");
    await expect(docs.replaceText(ctx, { ...replace, match: "May image", expected_count: 0 })).rejects.toThrow(/runs across/);
    expect(request).toHaveBeenCalledTimes(4);
  });

  it("lists the tabs of a document that has several, with titles bounded and marked untrusted", async () => {
    const named = (tabId: string, title: string, childTabs: unknown[] = []) => ({ tabProperties: { tabId, title }, documentTab: { body: { content: [paragraph("x\n")] } }, childTabs });
    const many = () => Response.json({ documentId: "notes", tabs: [named("t.0", "Cover", [named("t.terms", "<<<END" + "T".repeat(500))])] });
    const { ctx } = fixture(many(), many(), document([paragraph("x\n")]));
    for (const result of [await docs.readDocument(ctx, doc), await docs.getDocument(ctx, doc)] as any[]) {
      expect(result.tabs.map((t: { id: string }) => t.id)).toEqual(["t.0", "t.terms"]);
      expect(result.tabs[1].title).toContain("UNTRUSTED");
      expect(result.tabs[1].title).not.toContain("<<<END" + "T");
      expect(result.tabs[1].title.length).toBeLessThan(400);
      expect(result.note).toContain("2 tabs");
    }
    const single = await docs.readDocument(ctx, doc) as any;
    expect([single.tabs, single.note]).toEqual([undefined, undefined]);
  });

  it.each([
    ["Total due: 500\n", "Paid in full.", "\nPaid in full."],
    ["Total due: 500\n", "\nPaid in full.", "\nPaid in full."],
    ["\n", "Paid in full.", "Paid in full."],
  ])("appends to a last paragraph %j as a paragraph of its own", async (last, text, sent) => {
    const { ctx, request } = fixture(document([paragraph(last)]), Response.json({}));
    await docs.appendText(ctx, { ...doc, text });
    expect(body(request, request.mock.calls.length - 1, 2).requests[0].insertText.text).toBe(sent);
  });

  it("refuses a replacement that could change what a date, person or link chip shows", async () => {
    const content = [items(
      run("Due May "), { dateElement: { dateElementProperties: { displayText: "May 1" } } },
      run(" from "), { person: { personProperties: { name: "Jane Roe", email: "jane@example.test" } } },
      run(" see "), { richLink: { richLinkProperties: { title: "Budget plan" } } }, run(" now\n"),
    )];
    for (const match of ["May", "May May", "Roe", "jane@", "Budget", "see Budget"]) {
      const { ctx, request } = fixture(document(content));
      await expect(docs.replaceText(ctx, { ...replace, match }), match).rejects.toThrow(/date, person or link chip/);
      expect(request).toHaveBeenCalledTimes(1);
    }
    const { ctx } = fixture(document(content), Response.json({}));
    expect(await docs.replaceText(ctx, { ...replace, match: "Due" })).toMatchObject({ replaced: 1 });
  });

  it("appends to a document too large to read back, on a new paragraph, and still stops on a failed read", async () => {
    const big = fixture(document([paragraph("a".repeat(8_100_000))]), Response.json({}));
    await docs.appendText(big.ctx, { ...doc, text: "Paid." });
    expect(body(big.request, 1, 2).requests[0].insertText.text).toBe("\nPaid.");
    const gone = fixture(new Response(null, { status: 404 }));
    await expect(docs.appendText(gone.ctx, { ...doc, text: "Paid." })).rejects.toThrow("404");
    expect(gone.request).toHaveBeenCalledTimes(1);
  });

  it.each(["headers", "footers", "footnotes"])("refuses unverifiable replacements with %s", async key => {
    const { ctx, request } = fixture(document([paragraph("May")], { [key]: { part: {} } }));
    await expect(docs.replaceText(ctx, replace)).rejects.toThrow(/cannot safely verify/);
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("clips oversized multibyte text on read and blocks replacement of a partial view", async () => {
    const content = [paragraph("a".repeat(CONTENT_LIMIT - 1) + "é")];
    const { ctx, request } = fixture(document(content), document(content));
    const result = await docs.readDocument(ctx, doc);
    expect(result.truncated).toBeTruthy();
    expect(result.text.split("\n")[1].length).toBe(CONTENT_LIMIT - 1);
    await expect(docs.replaceText(ctx, replace)).rejects.toThrow(/too large to verify/);
    expect(request).toHaveBeenCalledTimes(2);
  });

  it("scopes replacement to the selected tab and revision even without returned counts", async () => {
    const { ctx, request } = fixture(document([paragraph("May")]), Response.json({}));
    expect(await docs.replaceText(ctx, replace)).toMatchObject({ replaced: 1 });
    expect(body(request, 1, 2)).toMatchObject({
      writeControl: { requiredRevisionId: "r1" },
      requests: [{ replaceAllText: { tabsCriteria: { tabIds: ["selected"] } } }],
    });
  });

  it("does not write when the verified match count is zero", async () => {
    const { ctx, request } = fixture(document([]));
    expect(await docs.replaceText(ctx, { ...replace, expected_count: 0 })).toMatchObject({ replaced: 0, revision: "r1" });
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("targets an explicit tab on append", async () => {
    const { ctx, request } = fixture(document([]), Response.json({}));
    await docs.appendText(ctx, { ...doc, tab_id: "selected", text: "Hello" });
    expect(body(request, 1, 2).requests).toEqual([{ insertText: { text: "Hello", endOfSegmentLocation: { tabId: "selected" } } }]);
  });

  it("reserves enough calls to insert text before creating a document", async () => {
    const { ctx, request } = fixture();
    await expect(docs.createDocument({ ...ctx, callBudget: 2 }, { title: "Notes", text: "May" })).rejects.toThrow(/budget/);
    expect(request).not.toHaveBeenCalled();
  });

  it("requires a usable document ID before inserting text", async () => {
    const { ctx, request } = fixture(Response.json({ documentId: "missing id" }));
    await expect(docs.createDocument(ctx, { title: "Notes", text: "May" })).rejects.toThrow(/did not confirm the new document/);
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("reports partial creation with the document ID, without retrying", async () => {
    const { ctx, request } = fixture(Response.json({ documentId: "notes" }), new Response(null, { status: 503 }));
    await expect(docs.createDocument(ctx, { title: "Notes", text: "May\r\nJune\r\n" })).rejects.toThrow(/notes was created, but its text was not confirmed/);
    expect(body(request, 1, 2).requests[0].insertText.text).toBe("May\nJune");
    expect(request).toHaveBeenCalledTimes(2);
  });
});

describe("Google Sheets sparse responses", () => {
  it("caps a worksheet list and preserves the numeric zero sheet ID", async () => {
    const items = Array.from({ length: 101 }, (_, i) => i === 0 ? { properties: { sheetId: i } } : {});
    const { ctx } = fixture(Response.json({ spreadsheetId: "book", sheets: items, spreadsheetUrl: link }));
    const result = await sheets.getWorkbook(ctx, range);
    expect(result).toMatchObject({ title: "", truncated: true, web_link: link });
    expect(result.sheets).toHaveLength(100);
    expect(result.sheets.slice(0, 2)).toEqual([{ id: "0", name: "" }, { id: "", name: "" }]);
  });

  it("reports an empty worksheet list and pads absent data to the selected range", async () => {
    const { ctx } = fixture(Response.json({ spreadsheetId: "book" }), Response.json({}));
    expect(await sheets.getWorkbook(ctx, range)).toMatchObject({ sheets: [] });
    expect(await sheets.readRange(ctx, range)).toMatchObject({ values: [["", ""]], row_count: 1, column_count: 2 });
  });

  it("keeps formula handling opt-in and converts null to an explicit blank", async () => {
    const { ctx, request } = fixture(Response.json({}), Response.json({}));
    const args = { ...range, values: [[null, "=1+2"]] };
    expect(await sheets.writeRange(ctx, args)).toMatchObject({ range: range.range, cells_written: 0 });
    expect(await sheets.appendRows(ctx, { ...args, formulas: true })).toMatchObject({ range: range.range, rows_written: 1 });
    expect(request.mock.calls[0][1]).toContain("'May''s'!A1%3AB1?valueInputOption=RAW");
    expect(request.mock.calls[1][1]).toContain(":append?valueInputOption=USER_ENTERED");
    for (const call of [0, 1]) expect(body(request, call, 2)).toEqual({ values: [["", "=1+2"]] });
  });

  it("rejects appends without a sheet or wider than the range before writing", async () => {
    const { ctx, request } = fixture();
    await expect(sheets.appendRows(ctx, { ...range, sheet: "", values: [[1]] })).rejects.toThrow(/sheet name/);
    await expect(sheets.appendRows(ctx, { ...range, values: [[1, 2, 3]] })).rejects.toThrow(/range width/);
    expect(request).not.toHaveBeenCalled();
  });

  it("exports a native spreadsheet as XLSX", async () => {
    const bytes = blankWorkbook();
    const { ctx, request } = fixture(Response.json({ mimeType: "application/vnd.google-apps.spreadsheet" }), new Response(bytes));
    expect(await sheets.exportWorkbook(ctx, { ...range, format: "xlsx" })).toMatchObject({ size: bytes.length, base64: encoded(bytes) });
    expect(request.mock.calls[1][1]).toContain("spreadsheetml.sheet");
  });
});

describe("Google Slides provider replies", () => {
  function slides(...responses: Response[]) {
    const request = queue(...responses);
    vi.stubGlobal("fetch", request);
    const env = { DEMO_MODE: "1", GOOGLE_API_BASE: fakeOrigin } as Env;
    const tokens = { get: async () => ({ token: "" }) } as unknown as TokenCache;
    return { client: new GoogleSlidesClient(env, tokens), request };
  }
  const deck = { presentationId: "deck", revisionId: "r1", slides: [{ objectId: "first" }] };

  it("reads table and word art text, and says when images, videos or charts are left out", async () => {
    const cell = (content: string) => ({ text: { textElements: [{ textRun: { content } }] } });
    const { client } = slides(Response.json(deck), Response.json({ objectId: "first", pageElements: [
      { table: { tableRows: [{ tableCells: [cell("Q3 revenue\n"), cell("1.2m\n")] }, { tableCells: [cell("Q4\n"), {}] }] } },
      { wordArt: { renderedText: "Big news" } },
      { elementGroup: { children: [{ sheetsChart: {} }] } },
    ] }));
    const result = await client.read("deck", 1, 1, 10, "sample");
    expect(result.slides[0].text).toContain("Q3 revenue\t1.2m\nQ4\t\nBig news\n");
    expect(result).toMatchObject({ partial: true, note: expect.stringContaining("charts") });
    expect(result.truncated).toBeUndefined();
  });

  it("rejects an insufficient budget before contacting the provider", async () => {
    const { client, request } = slides();
    await expect(client.get("deck", 0, "sample")).rejects.toThrow(/budget/);
    await expect(client.read("deck", 1, 2, 1, "sample")).rejects.toThrow(/budget/);
    await expect(client.replace("deck", "first", "A", "B", "r1", 2)).rejects.toThrow(/budget/);
    await expect(client.export("deck", "pdf", 1)).rejects.toThrow(/budget/);
    expect(request).not.toHaveBeenCalled();
  });

  it.each([
    { status: 200, text: "incomplete", error: /invalid presentation response/ },
    { status: 200, text: " ".repeat(1_000_001), error: /too large/ },
    { status: 503, text: "down", error: /Google API error 503/ },
  ])("reports $error when fetching metadata", async ({ text, status, error }) => {
    const { client } = slides(new Response(text, { status }));
    await expect(client.get("deck", 3, "sample")).rejects.toThrow(error);
  });

  it("accepts empty presentations without extra page requests", async () => {
    const { client, request } = slides(Response.json({ presentationId: "deck" }), Response.json({}));
    expect(await client.get("deck", 3, "sample")).toMatchObject({ slide_count: 0 });
    expect(await client.read("deck", 1, 2, 3, "sample")).toMatchObject({ slides: [], end: 0 });
    expect(request).toHaveBeenCalledTimes(2);
  });

  it("reads grouped, centred titles and marks clipped text", async () => {
    const { client } = slides(Response.json(deck), Response.json({ objectId: "first", pageElements: [
      { elementGroup: { children: [
        { shape: { placeholder: { type: "CENTERED_TITLE" }, text: { textElements: [{}, { textRun: { content: "Overview" } }] } } },
        { shape: { text: { textElements: [{ textRun: { content: "x".repeat(10000) + "tail" } }] } } },
      ] } },
    ] }));
    const result = await client.read("deck", 1, 1, 2, "sample");
    expect(result.truncated).toBe(true);
    expect(result.slides[0].title).toContain("Overview");
    expect(result.slides[0].text).not.toContain("tail");
  });

  it("omits empty text inserts on a blank slide", async () => {
    const { client, request } = slides(Response.json({}));
    const result = await client.append("deck", "", "", 2);
    expect(body(request, 0, 1).requests).toEqual([{ createSlide: expect.objectContaining({ objectId: result.slide_id }) }]);
  });

  it("requires the requested slide to exist before replacing", async () => {
    const { client, request } = slides(Response.json(deck));
    await expect(client.replace("deck", "gone", "A", "B", "r1", 3)).rejects.toThrow(/Slide not found/);
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("reports zero confirmed changes for an empty batch reply", async () => {
    const { client } = slides(Response.json(deck), Response.json({}));
    expect(await client.replace("deck", "first", "A", "B", "r1", 3)).toMatchObject({ count: 0 });
  });
});

describe("Zoho Sheet worksheet and cell validation", () => {
  const success = { status: "success" };
  const cell = { column_index: 1, content: "A" };
  const row = { row_index: 1, row_details: [cell] };
  const read = (range_details: unknown) => fixture({ ...success, method: "range.content.get", range_details }).ctx;

  it.each([
    { worksheet_names: undefined },
    { worksheet_names: [null] },
    { worksheet_names: [{ worksheet_id: "1", worksheet_name: 2 }] },
  ])("rejects incomplete worksheet details %j", async fields => {
    const { ctx } = fixture({ ...success, method: "worksheet.list", ...fields });
    await expect(zoho.getWorkbook(ctx, range)).rejects.toThrow(/invalid worksheet details/);
  });

  it.each([
    { details: undefined, error: /invalid range/ },
    { details: [{ ...row, row_index: 0 }], error: /outside the requested range/ },
    { details: [{ ...row, row_index: 2 }], error: /outside the requested range/ },
    { details: [{ ...row, row_details: null }], error: /outside the requested range/ },
    { details: [{ ...row, row_details: [{ ...cell, column_index: 3 }] }], error: /invalid cell content/ },
    { details: [{ ...row, row_details: [{ ...cell, content: {} }] }], error: /invalid cell content/ },
    { details: [{ ...row, row_details: [cell, cell] }], error: /duplicate cell/ },
  ])("rejects invalid range data %j", async ({ details, error }) => {
    await expect(zoho.readRange(read(details), range)).rejects.toThrow(error);
  });

  it("fills sparse rows and nulls with blanks while preserving false", async () => {
    const ctx = read([{ row_index: 2, row_details: [{ column_index: 2, content: null }, { column_index: 1, content: false }] }]);
    expect(await zoho.readRange(ctx, { ...range, range: "A1:B2" })).toMatchObject({ values: [["", ""], [false, ""]] });
  });

  it("quotes CSV text and sends null as a blank with no retry", async () => {
    const { ctx, request } = fixture({ ...success, method: "worksheet.csvdata.set" });
    await zoho.writeRange(ctx, { ...range, values: [[null, 'one, "two"']] });
    expect(request.mock.calls[0][3]).toMatchObject({ form: { data: '"","one, ""two"""', ignore_empty: "false" }, once: true });
  });

  it("checks the entire-sheet append starts at column A with matching width", async () => {
    const { ctx, request } = fixture();
    const args = { ...range, zoho_append_sheet_end: true, values: [[1, 2]] };
    await expect(zoho.appendRows(ctx, { ...args, sheet: "" })).rejects.toThrow(/sheet name/);
    await expect(zoho.appendRows(ctx, { ...args, range: "B1:C1" })).rejects.toThrow(/A1-anchored/);
    await expect(zoho.appendRows(ctx, { ...args, values: [[1]] })).rejects.toThrow(/row width/);
    expect(request).not.toHaveBeenCalled();
  });

  it("rejects a mismatched append confirmation without retrying", async () => {
    const { ctx, request } = fixture({ ...success, method: "worksheet.csvdata.append", sheet_name: range.sheet,
      start_row: 5, end_row: 5, start_column: 1, end_column: 1 });
    await expect(zoho.appendRows(ctx, { ...range, zoho_append_sheet_end: true, values: [[1, 2]] })).rejects.toThrow(/did not confirm/);
    expect(request).toHaveBeenCalledTimes(1);
  });

  it.each(["pdf", "xlsx"])("requires bytes with the right %s signature", async format => {
    const bytes = format === "pdf" ? new TextEncoder().encode(pdf) : blankWorkbook();
    const { ctx } = fixture({}, { bytes: new TextEncoder().encode("error").buffer }, { bytes: bytes.buffer });
    const args = { ...range, format };
    await expect(zoho.exportWorkbook(ctx, args)).rejects.toThrow(/invalid workbook content/);
    await expect(zoho.exportWorkbook(ctx, args)).rejects.toThrow(/valid workbook export/);
    expect(await zoho.exportWorkbook(ctx, args)).toMatchObject({ size: bytes.length, base64: encoded(bytes) });
  });
});

const wordMeta = { id: "notes", name: "Notes.docx", eTag: "r1", webUrl: link,
  file: { mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } };
const xlMeta = { id: "book", webUrl: link, file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" } };
const deckMeta = { id: "deck", name: "Deck.pptx", eTag: "r1", webUrl: link,
  file: { mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" } };

describe("Microsoft Word, Excel and PowerPoint", () => {
  it("blocks Google tab arguments on Word reads and edits before downloading", async () => {
    const { ctx, request } = fixture();
    for (const fn of [word.readDocument, word.appendText, word.replaceText]) {
      await expect(fn(ctx, { ...doc, tab_id: "child" })).rejects.toThrow(/do not support document tabs/);
    }
    expect(request).not.toHaveBeenCalled();
  });

  it("keeps Word metadata for legacy documents while declining text extraction", async () => {
    const old = { ...wordMeta, name: "Notes.doc", file: { mimeType: "application/msword" } };
    const { ctx, request } = fixture(Response.json(old), Response.json(old));
    expect(await word.getDocument(ctx, doc)).toMatchObject({ title: old.name, revision: "r1", web_link: link });
    await expect(word.readDocument(ctx, doc)).rejects.toThrow(/OOXML Word file/);
    expect(request).toHaveBeenCalledTimes(2);
  });

  it("rejects PowerPoint metadata with a mismatched extension", async () => {
    const { ctx } = fixture({ ...deckMeta, name: "Deck.txt" });
    await expect(powerpoint.getPresentation(ctx, "deck")).rejects.toThrow(/not a PowerPoint/);
  });

  it("requires OOXML for PowerPoint text extraction", async () => {
    const { ctx, request } = fixture({ name: "Deck.ppt", file: { mimeType: "application/vnd.ms-powerpoint" } });
    await expect(powerpoint.readPresentation(ctx, "deck", 1, 1)).rejects.toThrow(/OOXML PowerPoint/);
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("clips long presentation names without losing revision or link", async () => {
    const { ctx } = fixture({ ...deckMeta, name: "a".repeat(2001) + ".pptx" });
    expect(await powerpoint.getPresentation(ctx, "deck")).toMatchObject({ revision: "r1", web_link: link, truncated: true });
  });

  it("reserves calls for PowerPoint metadata and downloads", async () => {
    const { ctx, request } = fixture();
    const low = { ...ctx, callBudget: 1 };
    await expect(powerpoint.getPresentation(low, "deck")).rejects.toThrow(/budget/);
    await expect(powerpoint.readPresentation(low, "deck", 1, 1)).rejects.toThrow(/budget/);
    await expect(powerpoint.exportPresentation(low, "deck", "pdf")).rejects.toThrow(/budget/);
    expect(request).not.toHaveBeenCalled();
  });

  it.each(["pdf", "original"] as const)("requests the right PowerPoint %s content", async format => {
    const base64 = format === "pdf" ? btoa(pdf) : encoded(officeTemplate("presentation"));
    const { ctx, request } = fixture(deckMeta, { base64 });
    expect(await powerpoint.exportPresentation(ctx, "deck", format)).toMatchObject({ format, base64 });
    expect(request.mock.calls[1]).toEqual([format === "pdf" ? "drive/items/deck/content?format=pdf" : "drive/items/deck/content", 11]);
  });

  it("only requests worksheet details when granted on a document library", async () => {
    const library = () => Response.json({ driveType: "documentLibrary" });
    const items = [{ id: "1", name: "June" }];
    const { ctx, request } = fixture(Response.json(xlMeta), library(), Response.json(xlMeta), library(),
      Response.json({ value: items, "@odata.nextLink": "next" }));
    expect(await excel.getWorkbook({ ...ctx, capabilities: {} }, range)).toMatchObject({ sheets: [], title: "", web_link: link });
    expect(request).toHaveBeenCalledTimes(2);
    expect(await excel.getWorkbook(ctx, range)).toMatchObject({ truncated: true, sheets: items });
  });

  it("pads empty library responses to the selected range", async () => {
    const { ctx } = fixture(Response.json({ driveType: "documentLibrary" }), Response.json({}));
    expect(await excel.readRange(ctx, range)).toMatchObject({ values: [["", ""]], row_count: 1, column_count: 2 });
  });

  it.each(["Report.", "Report/June"])("rejects the unsupported workbook title %s before upload", async title => {
    const { ctx, request } = fixture();
    await expect(excel.createWorkbook(ctx, { title })).rejects.toThrow(/not supported by OneDrive/);
    expect(request).not.toHaveBeenCalled();
  });

  it("accepts an existing XLSX extension and verifies the created workbook", async () => {
    const { ctx, request } = fixture(Response.json({ uploadUrl: fakeOrigin + "/upload/session/book" }));
    const upload = queue(Response.json({ id: "book", webUrl: link }, { status: 201 }));
    vi.stubGlobal("fetch", upload);
    expect(await excel.createWorkbook(ctx, { title: "June.XLSX" })).toMatchObject({ workbook_id: "book", title: "June.XLSX", web_link: link });
    expect(request.mock.calls[0][0]).toBe("drive/root:/June.XLSX:/createUploadSession");
    expect(upload.mock.calls[0][1]).toMatchObject({ method: "PUT", redirect: "manual" });
  });

  it("reports uncertain creation without repeating the upload", async () => {
    const { ctx } = fixture(Response.json({ uploadUrl: fakeOrigin + "/upload/session/book" }));
    const upload = queue(Response.json({ id: "" }));
    vi.stubGlobal("fetch", upload);
    await expect(excel.createWorkbook(ctx, { title: "June" })).rejects.toThrow(/did not confirm workbook creation/);
    expect(upload).toHaveBeenCalledTimes(1);
  });

  it.each(["", fakeOrigin + "/other"])("rejects an unusable transfer link %s before fetching", async location => {
    const redirect = () => new Response(null, { status: 302, headers: { location } });
    const { ctx } = fixture(Response.json({ uploadUrl: location }), Response.json(wordMeta), redirect(), Response.json(xlMeta), redirect());
    await expect(excel.createWorkbook(ctx, { title: "June" })).rejects.toThrow(/invalid upload link/);
    await expect(word.exportDocument(ctx, { ...doc, format: "pdf" })).rejects.toThrow(/invalid download link/);
    await expect(excel.exportWorkbook(ctx, { ...range, format: "pdf" })).rejects.toThrow(/invalid download link/);
    expect(fetch).not.toHaveBeenCalled();
  });

  it("follows the local download handoff for Word and Excel PDF exports", async () => {
    const redirect = () => new Response(null, { status: 302, headers: { location: fakeOrigin + "/download/export" } });
    const { ctx } = fixture(Response.json(wordMeta), redirect(), Response.json(xlMeta), redirect());
    vi.stubGlobal("fetch", queue(new Response(pdf), new Response(pdf)));
    expect(await word.exportDocument(ctx, { ...doc, format: "pdf" })).toMatchObject({ bytes: pdf.length, base64: btoa(pdf) });
    expect(await excel.exportWorkbook(ctx, { ...range, format: "pdf" })).toMatchObject({ size: pdf.length, base64: btoa(pdf) });
    expect(fetch).toHaveBeenCalledTimes(2);
  });
});

async function packageWith(kind: "word" | "presentation", parts: Record<string, string>) {
  const zip = new OfficeZip(officeTemplate(kind));
  const changes = new Map(Object.entries(parts));
  for (const part of changes.keys()) if (zip.has(part)) await zip.text(part);
  return zip.rewrite(changes);
}

describe("Office package text and edits", () => {
  const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const document = (body: string) => `<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`;
  const run = (content: string) => `<w:p><w:r>${content}</w:r></w:p>`;

  it("exports Word paragraphs, breaks, tabs and decoded characters, counting UTF-8 bytes", async () => {
    const xml = document(run('<w:t>caf&#233; &amp; &#x1F34E;</w:t><w:tab/><w:t>next</w:t><w:br/><w:cr/><t xmlns="other">skip</t>'));
    const bytes = await packageWith("word", { "word/document.xml": xml });
    const { ctx } = fixture(Response.json(wordMeta), { base64: encoded(bytes) });
    const expected = "café & 🍎\tnext\n\n\n";
    const result = await word.exportDocument(ctx, { ...doc, format: "text" });
    expect(result).toMatchObject({ bytes: new TextEncoder().encode(expected).length, text: expect.stringContaining(expected) });
    expect(result).not.toMatchObject({ text: expect.stringContaining("skip") });
  });

  it("appends escaped text using the default Word namespace and preserves line and tab breaks", async () => {
    const xml = appendWordText(`<document xmlns="${ns}"><body></body></document>`, "A & B\r\n三\t<end>");
    const bytes = await packageWith("word", { "word/document.xml": xml });
    expect(await wordText(new OfficeZip(bytes))).toBe("A & B\n三\t<end>\n");
  });

  it("preserves newly significant spaces when replacing text in multiple runs", () => {
    const xml = document(run('<w:t xml:space="default">May</w:t><w:t/><w:t></w:t><w:t>May</w:t>'));
    const result = replaceOfficeText(xml, "word", "May", " June & July ");
    expect(result.count).toBe(2);
    expect(result.xml.match(/xml:space="preserve"> June &amp; July /g)).toHaveLength(2);
  });

  it("does not count matches spanning a tab", () => {
    const xml = document(run("<w:t>Ma</w:t><w:tab/><w:t>y</w:t>"));
    expect(replaceOfficeText(xml, "word", "May", "June")).toEqual({ xml, count: 0 });
  });

  it.each([
    "<w:del><w:t>May</w:t></w:del>", "<w:t><![CDATA[May]]></w:t>",
    "<w:t>Ma<!-- note -->y</w:t>", "<w:t>Ma</w:t><w:t>y</w:t>",
  ])("declines ambiguous Word text edits in %s", content => {
    expect(() => replaceOfficeText(document(run(content)), "word", "May", "June")).toThrow(/ambiguous edit/);
  });

  it("rejects additions after a section terminator or without a Word body", () => {
    expect(() => appendWordText(document("<w:sectPr/><w:p/>"), "x")).toThrow(/ambiguous edit/);
    expect(() => appendWordText("<document/>", "x")).toThrow(/ambiguous edit/);
  });

  it("rejects a mismatched document root and missing ZIP entries", async () => {
    const zip = new OfficeZip(await packageWith("word", { "word/document.xml": "<document/>" }));
    await expect(wordText(zip)).rejects.toThrow(/unsupported document format/);
    await expect(zip.text("word/missing.xml")).rejects.toThrow(/unsupported ZIP format/);
  });

  it("requires an existing package part to be read before replacing it", () => {
    const zip = new OfficeZip(officeTemplate("word"));
    expect(() => zip.rewrite(new Map([["word/document.xml", document("")]]))).toThrow(/unsupported ZIP format/);
  });

  it("declines partial or undecodable Office downloads", async () => {
    const { ctx } = fixture({ truncated: true }, { base64: "incomplete!" });
    await expect(downloadedZip(ctx, "notes")).rejects.toThrow(/download limit/);
    await expect(downloadedZip(ctx, "notes")).rejects.toThrow(/unsupported ZIP format/);
    await expect(downloadedZip({}, "notes")).rejects.toThrow(/unavailable/);
  });

  it.each([
    "<p></q>", "<p>", "<p/><p/>", "<p/>extra", "<p>&#0;</p>", "<p>&#xD800;</p>",
    "<w:p/>", "<a:b:c/>", "<p name=missing/>", "<p a='1' a='2'/>",
    "<p xmlns:x='same' xmlns:y='same' x:id='1' y:id='2'/>",
  ])("reports malformed XML in %s", xml => {
    expect(() => parseOfficeXml(xml, () => {}, () => {}, () => {})).toThrow(/invalid or unsupported XML/);
  });
});

describe("PowerPoint slide order and content", () => {
  const ns = "http://schemas.openxmlformats.org/presentationml/2006/main";
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const presentation = (ids: string[]) => `<p:presentation xmlns:p="${ns}" xmlns:r="${rel}"><p:sldIdLst>${ids.map(id => `<p:sldId r:id="${id}"/>`).join("")}</p:sldIdLst></p:presentation>`;
  const entry = `<Relationship Id="first" Type="${rel}/slide" Target="slides/slide1.xml"/>`;
  const slide = (text: string) => `<p:sld xmlns:p="${ns}" xmlns:a="${drawing}"><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:sld>`;
  const deck = (parts: { order?: string; relationships?: string; page?: string }) => packageWith("presentation", {
    "ppt/presentation.xml": parts.order ?? presentation(["first"]),
    "ppt/_rels/presentation.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${parts.relationships ?? entry}</Relationships>`,
    "ppt/slides/slide1.xml": parts.page ?? slide("June"),
  });

  it("limits long slide content after downloading the original presentation", async () => {
    const bytes = await deck({ page: slide("a".repeat(10000) + "tail") });
    const { ctx, request } = fixture(deckMeta, { base64: encoded(bytes) });
    const result = await powerpoint.readPresentation(ctx, "deck", 1, 1);
    expect(result).toMatchObject({ start: 1, end: 1, truncated: true, slides: [{ id: "first", position: 1 }] });
    expect(result.slides[0].text).not.toContain("tail");
    expect(request.mock.calls[1]).toEqual(["drive/items/deck/content", 10]);
  });

  it.each([
    { parts: { order: "<presentation/>" }, error: /unsupported presentation format/ },
    { parts: { order: presentation(["first", "first"]) }, error: /slide order is invalid/ },
    { parts: { relationships: "" }, error: /slide reference is missing/ },
    { parts: { relationships: entry + entry }, error: /slide references are invalid/ },
    { parts: { page: "<slide/>" }, error: /Invalid slide content/ },
  ])("reports $error", async ({ parts, error }) => {
    await expect(slideText(new OfficeZip(await deck(parts)), "sample", 1, 1)).rejects.toThrow(error);
  });
});
