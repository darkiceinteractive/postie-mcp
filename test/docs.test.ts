import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { http, HttpResponse } from "msw";
import { fake, installFake, registerGoogleArea } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { seed, stub } from "./helpers";
import { DOCS_SCOPES, DOCS_TOOLS } from "../src/docs-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { Budget } from "../src/docs-transport";
import { exportDocument } from "../src/outlook-docs";
import type { ToolCtx } from "../src/tools";

const calls: { method: string; url: string; body: any; auth: string | null }[] = [];
let text = "One match.\nSecond match.\n";
let revision = "rev-1";
let size = 4;
let failure = 0;
let rich = false;
let redirect = false;
let googleType = "application/vnd.google-apps.document";
let microsoftName = "Example.docx";
let microsoftType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const handlers = [
  http.all("https://gapi.test/*", async ({ request }) => {
    const url = new URL(request.url);
    const body = request.method === "POST" ? await request.json() : undefined;
    calls.push({ method: request.method, url: url.pathname, body, auth: request.headers.get("authorization") });
    if (failure) return HttpResponse.json({ error: {} }, { status: failure });
    if (url.pathname.endsWith("/export")) return new HttpResponse("x".repeat(size));
    if (url.pathname.startsWith("/drive/v3/files/")) return HttpResponse.json({ mimeType: googleType });
    if (url.pathname.endsWith(":batchUpdate")) return HttpResponse.json({ writeControl: { requiredRevisionId: "rev-2" }, replies: [{ replaceAllText: { occurrencesChanged: 2 } }] });
    if (url.pathname === "/v1/documents") return HttpResponse.json({ documentId: "new", revisionId: "rev-1" });
    return HttpResponse.json({ documentId: "doc-1", title: "Example", revisionId: revision, tabs: [{ tabProperties: { tabId: "tab-1" }, documentTab: { body: { content: [{ paragraph: { elements: rich ? [{ inlineObjectElement: {} }] : [{ textRun: { content: text } }] } }] } } }] });
  }),
  http.all("https://graph.test/v1.0/me/drive/items/*", async ({ request }) => {
    const url = new URL(request.url);
    calls.push({ method: request.method, url: url.pathname, body: undefined, auth: request.headers.get("authorization") });
    if (failure) return HttpResponse.json({ error: {} }, { status: failure });
    if (url.pathname.endsWith("/content")) return redirect ? new HttpResponse(null, { status: 302, headers: { location: "https://download.test/file" } }) : new HttpResponse("p".repeat(size));
    return HttpResponse.json({ id: "doc-1", name: microsoftName, file: { mimeType: microsoftType }, eTag: "rev-1", webUrl: "https://example.test/doc" });
  }),
  http.get("https://download.test/file", ({ request }) => {
    calls.push({ method: "GET", url: "/file", body: undefined, auth: request.headers.get("authorization") });
    return new HttpResponse("p".repeat(size));
  }),
];

beforeAll(() => { registerGoogleArea(...handlers); installFake(); });
beforeEach(async () => {
  calls.length = 0; text = "One match.\nSecond match.\n"; revision = "rev-1"; size = 4; failure = 0; rich = false; redirect = false;
  googleType = "application/vnd.google-apps.document"; microsoftName = "Example.docx";
  microsoftType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  fake.reset(); msFake.reset(); await reset(); await abortAllDurableObjects();
});
const google = () => seed("doc@example.test", { scopes: [...Object.values(DOCS_SCOPES).filter((s) => s.startsWith("https:")), ...["https://www.googleapis.com/auth/gmail.readonly", "https://www.googleapis.com/auth/gmail.modify", "https://www.googleapis.com/auth/gmail.compose"]] });
async function microsoft(scopes = [...MS_BASE_SCOPES, DOCS_SCOPES.microsoft]) {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  return stub().upsertAccount({ sub: "ms:docs", email: "word@example.test", refreshToken: "msrt-word@example.test", scopes, provider: "microsoft" });
}
async function call(name: string, args: Record<string, unknown>) {
  const result = await stub().callTool(name, args, "https://example.test");
  return { ...result, value: result.ok ? JSON.parse(result.text) : undefined };
}
const doc = { account: "doc", document_id: "doc-1" };
const word = { account: "word", document_id: "doc-1" };

describe("documents", () => {
  it("reads metadata and bounded text from Google", async () => {
    await google();
    expect((await call("get_document", doc)).value).toMatchObject({ document_id: "doc-1", revision: "rev-1", title: "Example" });
    expect((await call("read_document", doc)).value).toMatchObject({ tab_id: "tab-1", text: expect.stringContaining("One match") });
  });
  it("creates and appends multiline text", async () => {
    await google();
    expect((await call("create_document", { account: "doc", title: "New" })).value.created).toBe(1);
    expect((await call("append_document_text", { ...doc, text: "one\ntwo" })).value.inserted).toBe(1);
    // The fake document already ends with text, so the append starts a new paragraph.
    expect(calls.at(-1)?.body.requests[0].insertText.text).toBe("\none\ntwo");
  });
  it("guards replace by switch, revision and match count", async () => {
    const account = await google();
    const args = { ...doc, match: "match", replacement: "found", revision: "rev-1", expected_count: 2 };
    expect((await call("replace_document_text", args)).text).toMatch(/switched off/);
    await stub().setSwitch(account.sub, { group: "docs_replace" }, true);
    expect((await call("replace_document_text", { ...args, revision: "old" })).text).toMatch(/revision/);
    expect((await call("replace_document_text", { ...args, expected_count: 1 })).text).toMatch(/found 2/);
    expect((await call("replace_document_text", { ...args, match: "absent", expected_count: 0 })).value.replaced).toBe(0);
    expect(calls.some((x) => x.method === "POST")).toBe(false);
    expect((await call("replace_document_text", args)).value.replaced).toBe(2);
    expect(calls.at(-1)?.body.writeControl.requiredRevisionId).toBe("rev-1");
  });
  it("exports Google PDF and text with a byte cap", async () => {
    await google();
    expect((await call("export_document", { ...doc, format: "text" })).value.text).toContain("xxxx");
    size = 1_000_001;
    expect((await call("export_document", { ...doc, format: "pdf" })).value).toMatchObject({ bytes: 1_000_000, truncated: expect.any(String) });
  });
  it("refuses cross-type exports and metadata without requesting content", async () => {
    await google(); await microsoft();
    googleType = "application/vnd.google-apps.spreadsheet";
    expect((await call("export_document", { ...doc, format: "pdf" })).ok).toBe(false);
    microsoftName = "Example.xlsx";
    microsoftType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    expect((await call("get_document", word)).ok).toBe(false);
    expect((await call("export_document", { ...word, format: "pdf" })).ok).toBe(false);
    expect(calls.some((c) => /\/(export|content)$/.test(c.url))).toBe(false);
  });
  it("caps text after escaping untrusted delimiters", async () => {
    await google(); text = "<".repeat(600_000);
    const result = (await call("read_document", doc)).value;
    expect(result.truncated).toBeTruthy();
    const inner = result.text.split("\n")[1];
    expect(new TextEncoder().encode(inner).length).toBeLessThanOrEqual(1_000_000);
    expect(inner).not.toContain("<<<");
  });
  it("stops before an over-budget redirect fetch", async () => {
    const paths: string[] = [];
    const ctx = { alias: "word", graph: { graphFetch: async (path: string) => {
      paths.push(path);
      return path.includes("/content")
        ? new Response(null, { status: 302, headers: { location: "https://download.test/file" } })
        : Response.json({ name: microsoftName, file: { mimeType: microsoftType } });
    } } } as unknown as ToolCtx;
    await expect(exportDocument(ctx, { ...word, format: "pdf" }, new Budget(3))).rejects.toThrow(/budget exceeded/);
    expect(paths).toHaveLength(2);
    expect(calls).toHaveLength(0);
  });
  it("refuses create and append when edit is switched off or not granted", async () => {
    const account = await google();
    await stub().setSwitch(account.sub, { group: "docs_edit" }, false);
    expect((await call("create_document", { account: "doc", title: "A" })).ok).toBe(false);
    expect((await call("append_document_text", { ...doc, text: "A" })).ok).toBe(false);
    await seed("ungranted@example.test");
    expect((await call("create_document", { account: "ungranted", title: "A" })).ok).toBe(false);
    expect((await call("append_document_text", { account: "ungranted", document_id: "doc-1", text: "A" })).ok).toBe(false);
    expect(calls).toHaveLength(0);
  });
  it("truncates long text and shows items that are not text as placeholders", async () => {
    await google(); text = "a".repeat(1_000_001);
    expect((await call("read_document", doc)).value.truncated).toBeTruthy();
    rich = true;
    expect((await call("read_document", doc)).value).toMatchObject({ text: expect.stringContaining("[image]"), note: expect.stringContaining("will not include them") });
  });
  it("accepts the tab ids Google gives, such as t.0, in every tool that takes one", () => {
    const more: Record<string, object> = { read_document: {}, append_document_text: { text: "y" }, replace_document_text: { match: "x", replacement: "y", revision: "r1", expected_count: 1 } };
    for (const [name, args] of Object.entries(more)) {
      const input = DOCS_TOOLS.find((tool) => tool.name === name)!.input;
      expect(input.safeParse({ ...doc, tab_id: "t.0", ...args }).success, name).toBe(true);
      expect(input.safeParse({ ...doc, tab_id: "t/0", ...args }).success, name).toBe(false);
    }
  });
  it("reads Microsoft metadata and exports PDF through a redirect", async () => {
    await microsoft(); redirect = true;
    expect((await call("get_document", word)).value).toMatchObject({ title: "Example.docx", revision: "rev-1" });
    expect((await call("export_document", { ...word, format: "pdf" })).value).toMatchObject({ bytes: 4, format: "pdf" });
    expect(calls.at(-1)?.auth).toBeNull();
    expect((await call("export_document", { ...word, format: "text" })).ok).toBe(false);
    size = 1_000_001;
    expect((await call("export_document", { ...word, format: "pdf" })).value).toMatchObject({ bytes: 1_000_000, truncated: expect.any(String) });
  });
  it("requires Microsoft write permission and the replace switch", async () => {
    const account = await microsoft();
    expect((await call("append_document_text", { ...word, text: "x" })).text).toMatch(/needs_scopes/);
    const args = { ...word, match: "x", replacement: "y", revision: "r", expected_count: 1 };
    expect((await call("replace_document_text", args)).text).toMatch(/switched off/);
    await stub().setSwitch(account.sub, { group: "docs_replace" }, true);
    expect((await call("replace_document_text", args)).text).toMatch(/needs_scopes/);
    expect(calls).toHaveLength(0);
  });
  it("enforces permission and read switch before requests", async () => {
    const account = await seed("doc@example.test");
    expect((await call("get_document", doc)).ok).toBe(false);
    expect(calls).toHaveLength(0);
    await google();
    await stub().setSwitch(account.sub, { group: "docs" }, false);
    expect((await call("get_document", doc)).text).toMatch(/switched off/);
    expect(calls).toHaveLength(0);
  });
  it("refuses Microsoft requests without file permission", async () => {
    await microsoft(MS_BASE_SCOPES);
    expect((await call("get_document", word)).ok).toBe(false);
    expect((await call("export_document", { ...word, format: "pdf" })).ok).toBe(false);
    expect(calls).toHaveLength(0);
  });
  it("maps provider failures", async () => {
    await google(); failure = 403;
    expect((await call("get_document", doc)).text).toMatch(/Google.*403/);
    await microsoft();
    expect((await call("get_document", word)).text).toMatch(/Microsoft.*403/);
  });
  it("refuses work above its request budget", () => {
    const budget = new Budget(2); budget.take();
    expect(() => budget.take()).toThrow(/budget exceeded/);
  });
});
