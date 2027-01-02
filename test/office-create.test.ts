import { afterEach, describe, expect, it, vi } from "vitest";
import { GraphClient } from "../src/graph";
import { createDocument } from "../src/outlook-docs";
import { createPresentation } from "../src/outlook-slides";
import { DOCS_TOOLS } from "../src/docs-tools";
import { SLIDES_TOOLS } from "../src/slides-tools";
import type { ToolCtx } from "../src/tools";
import { officeTemplate } from "../src/office-templates";
import { OfficeZip } from "../src/office-zip";

const reply = (value: unknown, status = 200) => Response.json(value, { status });
function fake(url = "https://upload.test/session") {
  const calls: { path: string; init: RequestInit }[] = [];
  const graph = { demoMode: false, env: {}, transfer: GraphClient.prototype.transfer, sheetsFetch: async (path: string, init: RequestInit) => { calls.push({ path, init }); return reply({ uploadUrl: url }); } };
  return { calls, ctx: { alias: "sample", graph, callBudget: 36 } as unknown as ToolCtx };
}
afterEach(() => vi.unstubAllGlobals());

describe("Microsoft Office file creation", () => {
  it("packages the Word main document and an empty presentation with linked master, layout, theme and properties", async () => {
    const word = new OfficeZip(officeTemplate("word"));
    expect(await word.text("_rels/.rels")).toContain('Target="word/document.xml"');
    expect(await word.text("word/document.xml")).toContain("<w:body><w:p/>");
    const ppt = new OfficeZip(officeTemplate("presentation"));
    expect(await ppt.text("[Content_Types].xml")).toContain('PartName="/ppt/slideMasters/slideMaster1.xml"');
    expect(await ppt.text("ppt/presentation.xml")).toContain('<p:sldMasterId id="2147483648" r:id="rId1"/>');
    expect(await ppt.text("ppt/_rels/presentation.xml.rels")).toContain('Target="slideMasters/slideMaster1.xml"');
    expect(await ppt.text("ppt/_rels/presentation.xml.rels")).toContain('Target="presProps.xml"');
    expect(await ppt.text("ppt/presProps.xml")).toContain("presentationPr");
    expect(await ppt.text("ppt/slideMasters/slideMaster1.xml")).toContain('r:id="rId1"');
    expect(await ppt.text("ppt/slideMasters/_rels/slideMaster1.xml.rels")).toContain('Target="../slideLayouts/slideLayout1.xml"');
    expect(await ppt.text("ppt/slideMasters/_rels/slideMaster1.xml.rels")).toContain('Target="../theme/theme1.xml"');
    expect(await ppt.text("ppt/slideLayouts/slideLayout1.xml")).toContain('type="blank"');
    expect(await ppt.text("ppt/slideLayouts/_rels/slideLayout1.xml.rels")).toContain('Target="../slideMasters/slideMaster1.xml"');
    expect(await ppt.text("ppt/theme/theme1.xml")).toContain("<a:themeElements>");
  });
  it.each(["word", "presentation"] as const)("uses a conflict-fail upload session for %s", async kind => {
    const f = fake();
    const upload = vi.fn(async (_url: URL | string, _init?: RequestInit) => reply({ id: "created", name: "Example", eTag: "rev" }, 201));
    vi.stubGlobal("fetch", upload);
    const result = kind === "word" ? await createDocument(f.ctx, { title: "Example" }) : await createPresentation(f.ctx, "Example");
    expect(result).toMatchObject(kind === "word" ? { document_id: "created", created: 1 } : { presentation_id: "created", count: 1 });
    expect(f.calls[0].path).toContain(kind === "word" ? "Example.docx" : "Example.pptx");
    expect(JSON.parse(String(f.calls[0].init.body)).item["@microsoft.graph.conflictBehavior"]).toBe("fail");
    const request = upload.mock.calls[0][1] as RequestInit;
    expect(new Headers(request.headers).has("authorization")).toBe(false);
    expect((request.body as Uint8Array).slice(0, 4)).toEqual(new Uint8Array([80, 75, 3, 4]));
  });

  it("rejects invalid titles and budget before sending requests", async () => {
    const f = fake();
    await expect(createDocument(f.ctx, { title: "bad/name" })).rejects.toThrow(/title/i);
    f.ctx.callBudget = 2;
    await expect(createPresentation(f.ctx, "Example")).rejects.toThrow("budget");
    expect(f.calls).toHaveLength(0);
  });

  it("rejects invalid transfer links and ambiguous upload outcomes", async () => {
    const bad = fake("http://upload.test/session");
    await expect(createPresentation(bad.ctx, "Example")).rejects.toThrow("invalid upload link");
    const f = fake();
    vi.stubGlobal("fetch", vi.fn(async () => reply({}, 201)));
    await expect(createDocument(f.ctx, { title: "Example" })).rejects.toThrow("Check the destination before retrying");
  });

  it("reports a filename conflict without claiming creation", async () => {
    const f = fake();
    vi.stubGlobal("fetch", vi.fn(async () => reply({}, 409)));
    await expect(createPresentation(f.ctx, "Example")).rejects.toThrow("already exists");
  });

  it("requires the write grant for both create tools", () => {
    expect(DOCS_TOOLS.find(t => t.name === "create_document")?.msScope).toBe("Files.ReadWrite");
    expect(SLIDES_TOOLS.find(t => t.name === "create_presentation")?.msScope).toBe("Files.ReadWrite");
  });
});
