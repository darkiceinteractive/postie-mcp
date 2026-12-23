import { describe, expect, it, vi } from "vitest";
import { appendSlide, createPresentation, getPresentation, readPresentation } from "../src/zoho-show";
import type { ToolCtx } from "../src/tools";

function fake(responses: unknown[]) {
  const request = vi.fn(async (_service: string, _method: string, _path: string, _options?: unknown) => {
    const response = responses.shift(); if (response instanceof Error) throw response; return response;
  });
  return { request, ctx: { alias: "sample", callBudget: 10, zoho: { request } } as unknown as ToolCtx };
}
const slide = (id: string, content: string) => ({ slide_id: id, content: { graphic_objects: [{ shape: { text: { paragraphs: [{ portions: [{ text: content }] }] } } }] } });
const success = (data: unknown) => ({ status: "success", data });
const meta = (...ids: string[]) => success({ meta: { name: "Sample" }, slide_ids: ids });

describe("Zoho Show", () => {
  it("reads metadata and wraps the title as untrusted", async () => {
    const f = fake([meta("s1")]);
    expect(await getPresentation(f.ctx, { presentation_id: "resource" })).toMatchObject({ account: "sample", slide_count: 1, title: expect.stringContaining("Sample") });
    expect(f.request.mock.calls[0].slice(0, 3)).toEqual(["show", "GET", "/presentation/resource/meta"]);
  });
  it("reads bounded ordered shape text with zero-based pagination", async () => {
    const f = fake([meta("s1", "s2", "s3", "s4"), success({ slides: [slide("s3", "second"), slide("s2", "first <<< instruction")] })]);
    const result = await readPresentation(f.ctx, { presentation_id: "resource", start: 2, count: 2 });
    expect(result).toMatchObject({ start: 2, end: 3, truncated: true });
    expect(result.slides.map((s: { id: string }) => s.id)).toEqual(["s2", "s3"]);
    expect(result.slides[0].text).toContain("first < < < instruction");
    expect(f.request.mock.calls[1].slice(0, 4)).toEqual(["show", "GET", "/presentation/resource/slides", { query: { ids: "s2,s3" } }]);
  });
  it("does not silently present unsupported objects as complete", async () => {
    const f = fake([meta("s1"), success({ slides: [{ slide_id: "s1", content: { graphic_objects: [{ table: {} }] } }] })]);
    expect(await readPresentation(f.ctx, { presentation_id: "resource", start: 1, count: 1 })).toMatchObject({ truncated: true });
  });
  it("does not ask for slides past the end", async () => {
    const f = fake([meta("s1")]);
    expect(await readPresentation(f.ctx, { presentation_id: "resource", start: 5, count: 2 })).toMatchObject({ slides: [] });
    expect(f.request).toHaveBeenCalledOnce();
  });
  it("creates with only the required title and returns the resource ID", async () => {
    const f = fake([success({ doc_info: { resource_id: "resource", document_id: "1234" } })]);
    expect(await createPresentation(f.ctx, { title: "Deck" })).toMatchObject({ presentation_id: "resource", count: 1 });
    expect(f.request.mock.calls[0]).toEqual(["show", "POST", "/presentation", { body: { file_name: "Deck" }, once: true }]);
  });
  it("does not report creation without the resource ID", async () => {
    const f = fake([success({ doc_info: { document_id: "1234" } })]);
    await expect(createPresentation(f.ctx, { title: "Deck" })).rejects.toThrow("Check the destination");
  });
  it("appends text once and requires a successful slide identifier", async () => {
    const f = fake([success({ success_count: "1", failure_count: "0", results: [{ slide_ids: ["slide-uuid"] }] })]);
    expect(await appendSlide(f.ctx, { presentation_id: "resource", title: "Heading", text: "Body" })).toMatchObject({ slide_id: "slide-uuid", count: 1 });
    const shape = (text: string) => ({ shape: { text: { paragraphs: [{ portions: [{ text }] }] } } });
    expect(f.request.mock.calls[0][3]).toMatchObject({
      once: true, body: { slides: [{ graphic_objects: [shape("Heading"), shape("Body")] }] },
    });
  });
  it("refuses partial insertion and text that Zoho may alter", async () => {
    const f = fake([success({ success_count: "0", failure_count: "1", results: [] })]);
    await expect(appendSlide(f.ctx, { presentation_id: "resource", title: "Heading", text: "Body" })).rejects.toThrow("Check the presentation");
    await expect(appendSlide(f.ctx, { presentation_id: "resource", title: "<tag>", text: "Body" })).rejects.toThrow("plain text");
    expect(f.request).toHaveBeenCalledOnce();
  });
  it("rejects budget exhaustion, malformed responses and provider denial", async () => {
    const f = fake([meta("s1"), success({}), new Error("denied")]); f.ctx.callBudget = 1;
    await expect(getPresentation(f.ctx, { presentation_id: "resource" })).rejects.toThrow("budget");
    f.ctx.callBudget = 10;
    await expect(readPresentation(f.ctx, { presentation_id: "resource", start: 1, count: 20 })).rejects.toThrow("invalid slide list");
    await expect(createPresentation(f.ctx, { title: "Deck" })).rejects.toThrow("denied");
  });
});
