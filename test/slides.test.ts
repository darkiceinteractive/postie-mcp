import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { http, HttpResponse } from "msw";
import { fake, installFake, registerGoogleArea } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { seed, stub } from "./helpers";
import { ALL_SCOPES } from "./scopes";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { SLIDES_SCOPES } from "../src/slides-tools";
import { GoogleSlidesClient } from "../src/google-slides";
import { GraphClient } from "../src/graph";
import type { Env } from "../src/env";
import type { TokenCache } from "../src/gmail";
import { SERVICES } from "../src/providers";

const calls: { method: string; path: string; body?: any }[] = [];
let failing = false;
let bytes = 12;
let pages: any[] = [];
let googleType = "application/vnd.google-apps.presentation";
let microsoftType = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
let microsoftName = "Example.pptx";
let googleTitle = "Example";
const shape = (text: string, type = "BODY") => ({ shape: { placeholder: { type }, text: { textElements: [{ textRun: { content: text } }] } } });
const deck = () => ({ presentationId: "deck", title: googleTitle, revisionId: "rev1", slides: pages.map(({ objectId }) => ({ objectId })) });
const routes = [
  http.all("https://gapi.test/v1/presentations*", async ({ request }) => {
    const url = new URL(request.url);
    const body = request.method === "POST" ? await request.json() : undefined;
    calls.push({ method: request.method, path: url.pathname, body });
    if (failing) return HttpResponse.json({ error: { message: "Unavailable" } }, { status: 503 });
    if (url.pathname.endsWith(":batchUpdate")) return HttpResponse.json({ replies: [{ replaceAllText: { occurrencesChanged: 1 } }] });
    const page = /\/pages\/([^/]+)$/.exec(url.pathname);
    if (page) return HttpResponse.json(pages.find((p) => p.objectId === page[1]));
    return HttpResponse.json(deck());
  }),
  http.get("https://gapi.test/drive/v3/files/:id/export", ({ request }) => {
    calls.push({ method: "GET", path: new URL(request.url).pathname + new URL(request.url).search });
    if (failing) return HttpResponse.json({ error: { message: "Unavailable" } }, { status: 503 });
    return new HttpResponse(new Uint8Array(bytes));
  }),
  http.get("https://gapi.test/drive/v3/files/:id", ({ request }) => {
    calls.push({ method: "GET", path: new URL(request.url).pathname });
    return HttpResponse.json({ mimeType: googleType });
  }),
  http.get("https://graph.test/v1.0/me/drive/items/:id", ({ request }) => {
    calls.push({ method: "GET", path: new URL(request.url).pathname });
    if (failing) return HttpResponse.json({ error: { message: "Missing" } }, { status: 404 });
    return HttpResponse.json({ id: "deck", name: microsoftName, file: { mimeType: microsoftType }, webUrl: "https://example.test/deck", eTag: "rev1" });
  }),
  http.get("https://graph.test/v1.0/me/drive/items/:id/content", ({ request }) => {
    calls.push({ method: "GET", path: new URL(request.url).pathname + new URL(request.url).search });
    if (failing) return HttpResponse.json({ error: { message: "Bad format" } }, { status: 400 });
    return new HttpResponse(null, { status: 302, headers: { location: "https://download.test/deck" } });
  }),
  http.get("https://download.test/deck", ({ request }) => {
    calls.push({ method: "GET", path: new URL(request.url).pathname });
    expect(request.headers.get("authorization")).toBeNull();
    return new HttpResponse(new Uint8Array(bytes));
  }),
];
const call = async (name: string, args: Record<string, unknown>) => {
  const response = await stub().callTool(name, args, "https://example.test");
  return { ...response, data: response.ok ? JSON.parse(response.text) : undefined };
};
const g = { account: "g", presentation_id: "deck" };
const m = { account: "m", presentation_id: "deck" };

beforeAll(() => { registerGoogleArea(...routes); installFake(); });
beforeEach(async () => {
  fake.reset(); msFake.reset(); calls.length = 0; failing = false; bytes = 12;
  googleType = "application/vnd.google-apps.presentation";
  microsoftType = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
  microsoftName = "Example.pptx"; googleTitle = "Example";
  pages = [{ objectId: "s1", pageElements: [shape("First", "TITLE"), { elementGroup: { children: [shape("Nested text")] } }] }, { objectId: "s2", pageElements: [] }];
  await reset(); await abortAllDurableObjects();
});

async function accounts() {
  const google = await seed("g@example.test", { scopes: [...ALL_SCOPES, ...Object.values(SLIDES_SCOPES)] });
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  await stub().upsertAccount({ sub: "ms:test", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: [...MS_BASE_SCOPES, "Files.Read"], provider: "microsoft" });
  return google;
}

describe("slides", () => {
  it("registers the exact consent scopes", () => {
    expect(SERVICES.slides.scopes).toEqual({ google: [SLIDES_SCOPES.read, SLIDES_SCOPES.drive, SLIDES_SCOPES.edit], microsoft: ["Files.Read"], zoho: [] });
  });
  it("adds slide scopes to existing account grants", async () => {
    const a = await seed("g@example.test");
    expect((await stub().linkScopes(a.sub, "google", ["slides"]))?.scopes).toEqual([...ALL_SCOPES, SLIDES_SCOPES.read, SLIDES_SCOPES.drive, SLIDES_SCOPES.edit]);
  });
  it("reads Google metadata, ordered nested text and empty slides", async () => {
    await accounts();
    expect((await call("get_presentation", g)).data).toMatchObject({ presentation_id: "deck", revision: "rev1", slide_count: 2 });
    const r = await call("read_slides", g);
    expect(r.data.slides.map((s: any) => s.id)).toEqual(["s1", "s2"]);
    expect(r.data.slides[0].title).toContain("First");
    expect(r.data.slides[0].text).toContain("Nested text");
    expect(r.data.slides[1].text).toContain("UNTRUSTED");
  });
  it("caps the interval and long text with a truncation note", async () => {
    await accounts(); pages[0].pageElements.push(shape("x".repeat(11000)));
    const r = await call("read_slides", { ...g, count: 1 });
    expect(r.data).toMatchObject({ truncated: true, start: 1, end: 1 });
    expect(r.data.slides[0].text.length).toBeLessThan(11000);
  });
  it("creates, appends in order and guards a slide-scoped replacement", async () => {
    const a = await accounts();
    expect((await call("create_presentation", { account: "g", title: "New" })).ok).toBe(true);
    expect((await call("append_slide", { ...g, title: "Title", text: "Body" })).ok).toBe(true);
    const batch = calls.find((c) => c.body?.requests?.[0]?.createSlide)?.body.requests;
    expect(batch.map((x: any) => Object.keys(x)[0])).toEqual(["createSlide", "insertText", "insertText"]);
    const args = { ...g, slide_id: "s1", find: "old", replace: "new", revision: "rev1" };
    expect((await call("replace_slide_text", args)).text).toMatch(/switched off/);
    await stub().setSwitch(a.sub, { group: "slides_replace" }, true);
    const before = calls.filter((c) => c.path.endsWith(":batchUpdate")).length;
    expect((await call("replace_slide_text", { ...args, revision: "stale" })).text).toMatch(/revision changed/);
    expect(calls.filter((c) => c.path.endsWith(":batchUpdate")).length).toBe(before);
    expect((await call("replace_slide_text", args)).data.count).toBe(1);
    const replacement = calls.find((c) => c.body?.requests?.[0]?.replaceAllText)?.body;
    expect(replacement.writeControl.requiredRevisionId).toBe("rev1");
    expect(replacement.requests[0].replaceAllText.pageObjectIds).toEqual(["s1"]);
  });
  it("exports bounded bytes for both providers and follows Graph redirects without credentials", async () => {
    await accounts(); bytes = 1_000_001;
    for (const args of [g, m]) {
      const r = await call("export_presentation", { ...args, format: "pdf" });
      expect(r.data).toMatchObject({ format: "pdf", bytes: 1_000_000, truncated: true });
    }
    expect((await call("get_presentation", m)).data).toMatchObject({ title: expect.stringContaining("Example.pptx"), revision: "rev1" });
    expect((await call("export_presentation", { ...m, format: "original" })).ok).toBe(true);
    expect((await call("export_presentation", { ...g, format: "original" })).ok).toBe(true);
    expect(calls.some((c) => c.path.includes("mimeType=application%2Fpdf"))).toBe(true);
    expect(calls.some((c) => c.path.includes("mimeType=application%2Fvnd.openxmlformats-officedocument.presentationml.presentation"))).toBe(true);
    expect(calls.some((c) => c.path.endsWith("/content?format=pdf"))).toBe(true);
    expect(calls.some((c) => c.path.endsWith("/content"))).toBe(true);
  });
  it("refuses cross-type exports and Microsoft metadata before any content request", async () => {
    await accounts(); googleType = "application/vnd.google-apps.document";
    microsoftName = "Example.docx";
    microsoftType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    expect((await call("export_presentation", { ...g, format: "pdf" })).ok).toBe(false);
    expect((await call("get_presentation", m)).ok).toBe(false);
    expect((await call("export_presentation", { ...m, format: "original" })).ok).toBe(false);
    expect(calls.some((c) => /\/(export|content)(\?|$)/.test(c.path))).toBe(false);
  });
  it("marks and caps titles and refuses an oversized page response", async () => {
    await accounts(); googleTitle = "<".repeat(3000); microsoftName = "x".repeat(3000) + ".pptx";
    for (const args of [g, m]) {
      const result = (await call("get_presentation", args)).data;
      expect(result.truncated).toBe(true);
      expect(result.title).toContain("UNTRUSTED");
      expect(result.title.length).toBeLessThan(5000);
    }
    pages[0].pageElements = [shape("x".repeat(1_000_001))];
    expect((await call("read_slides", g)).text).toMatch(/too large/);
    expect(calls.filter((c) => c.path.includes("/pages/")).length).toBe(1);
  });
  it("counts Google page requests and the Microsoft redirect", async () => {
    const tokens = { get: async () => ({ token: "fake-token" }) } as unknown as TokenCache;
    const google = new GoogleSlidesClient({ GOOGLE_API_BASE: "https://gapi.test" } as Env, tokens);
    const result = await google.read("deck", 1, 20, 2, "g");
    expect(result.slides).toHaveLength(1);
    expect(calls.filter((c) => c.path.includes("/pages/")).length).toBe(1);
    const graph = new GraphClient({ GRAPH_API_BASE: "https://graph.test" } as Env, tokens, {});
    await expect(graph.download("drive/items/deck/content", 1)).rejects.toThrow(/budget exceeded/);
    expect(calls.some((c) => c.path === "/deck")).toBe(false);
  });
  it("refuses a Microsoft account without Files.Read", async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await stub().upsertAccount({ sub: "ms:test", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: MS_BASE_SCOPES, provider: "microsoft" });
    expect((await call("get_presentation", m)).ok).toBe(false);
    expect((await call("export_presentation", { ...m, format: "pdf" })).ok).toBe(false);
    expect(calls).toHaveLength(0);
  });
  it("refuses unsupported Microsoft tools, missing permission and switched-off writes", async () => {
    const a = await accounts();
    for (const [name, args] of [["read_slides", m], ["create_presentation", { account: "m", title: "x" }], ["append_slide", { ...m, title: "x", text: "y" }], ["replace_slide_text", { ...m, slide_id: "s1", find: "x", replace: "y", revision: "r" }]] as const) {
      expect((await call(name, args)).text).toMatch(/not available/);
    }
    await stub().setSwitch(a.sub, { group: "slides_edit" }, false);
    expect((await call("append_slide", { ...g, title: "x", text: "y" })).text).toMatch(/switched off/);
    expect(calls).toHaveLength(0);
    await seed("ungranted@example.test");
    expect((await call("get_presentation", { account: "ungranted", presentation_id: "deck" })).text).toMatch(/needs_scopes/);
  });
  it("maps provider errors and rejects work above the request budget", async () => {
    await accounts(); failing = true;
    expect((await call("get_presentation", g)).text).toMatch(/Google API error 503/);
    expect((await call("get_presentation", m)).text).toMatch(/Microsoft Graph error 404/);
    expect((await call("export_presentation", m)).text).toMatch(/Microsoft Graph error 404/);
    const client = new GoogleSlidesClient({} as Env, {} as TokenCache);
    await expect(client.get("deck", 0, "g")).rejects.toThrow(/budget exceeded/);
    await expect(client.replace("deck", "s1", "a", "b", "r", 2)).rejects.toThrow(/budget exceeded/);
  });
});
