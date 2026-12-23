import { describe, it, expect, vi } from "vitest";
import type { ToolCtx } from "../src/tools";
import { createDocument, getDocument, readDocument } from "../src/zoho-writer";
import { getPresentation, readPresentation, appendSlide } from "../src/zoho-show";

function client(...responses: unknown[]) {
  const request = vi.fn(async () => responses.shift());
  return { ctx: { alias: "review", zoho: { request } } as unknown as ToolCtx, request };
}
const doc = { document_id: "file", document_name: "Plan", type: "document" };
const range = { presentation_id: "slides", start: 1, count: 1 };
const ok = (data: unknown) => ({ status: "success", data });
const deck = ok({ meta: {}, slide_ids: ["s"] });

describe("Writer response validation", () => {
  it.each([{ ...doc, document_id: "other" }, { ...doc, type: "folder" }, { ...doc, document_name: null }])(
    "rejects conflicting metadata %j before download", async value => {
      const { ctx, request } = client(value);
      await expect(readDocument(ctx, doc)).rejects.toThrow(/requested document/);
      expect(request).toHaveBeenCalledTimes(1);
    });
  it("does not retry an unconfirmed create", async () => {
    const { ctx, request } = client({ type: "document" });
    await expect(createDocument(ctx, { title: "Review" })).rejects.toThrow(/did not confirm/);
    expect(request).toHaveBeenCalledTimes(1);
  });
  it("refuses an unexpected file type returned for a text download", async () => {
    const { ctx } = client(doc, { type: "text/html", bytes: new ArrayBuffer(4) });
    await expect(readDocument(ctx, doc)).rejects.toThrow(/unexpected file type/);
  });
  it("rejects inconsistent service, identifier, tab and request budget locally", async () => {
    const { ctx, request } = client();
    await expect(getDocument({ ...ctx, zoho: undefined }, doc)).rejects.toThrow(/account/);
    await expect(getDocument(ctx, { document_id: "" })).rejects.toThrow(/identifier/);
    await expect(readDocument(ctx, { ...doc, tab_id: "tab" })).rejects.toThrow(/tabs/);
    await expect(readDocument({ ...ctx, callBudget: 2 }, doc)).rejects.toThrow(/budget/);
    expect(request).not.toHaveBeenCalled();
  });
});

describe("Show partial and ambiguous responses", () => {
  it.each([{ slide_ids: null, meta: {} }, { slide_ids: [""], meta: {} }, { slide_ids: [], meta: null }, { slide_ids: [], meta: "invalid" }])("validates metadata %j", async meta => {
    await expect(getPresentation(client(ok(meta)).ctx, range)).rejects.toThrow(/metadata/);
  });
  it("distinguishes untitled and truncated presentations", async () => {
    const { ctx } = client(ok({ meta: {}, slide_ids: [] }), ok({ meta: { name: "a".repeat(2001) }, slide_ids: [] }));
    expect(await getPresentation(ctx, range)).not.toHaveProperty("truncated");
    expect(await getPresentation(ctx, range)).toMatchObject({ truncated: true });
  });
  it.each([null, {}, { slide_id: "" }, { slide_id: "s", content: 7 }])("rejects an incomplete slide %j", async slide => {
    await expect(readPresentation(client(deck, ok({ slides: [slide] })).ctx, range)).rejects.toThrow(/invalid slide/);
  });
  const shape = (text: string) => ({ shape: { text: { paragraphs: [{ portions: [{ text }] }] } } });
  it.each([
    ["missing shape", [null]], ["invalid group", [{ group_shape: {} }]], ["missing paragraphs", [{ shape: { text: {} } }]],
    ["missing portions", [{ shape: { text: { paragraphs: [{}] } } }]], ["large shape", [shape("a".repeat(10001))]],
    ["many shapes", Array.from({ length: 5001 }, () => ({ shape: {} }))], ["invalid list", "text"],
  ] as const)("marks %s as partial instead of implying a complete read", async (_, objects) => {
    const { ctx } = client(deck, ok({ slides: [{ slide_id: "s", content: { graphic_objects: objects } }] }));
    expect(await readPresentation(ctx, range)).toMatchObject({ truncated: true });
  });
  it("checks that a blank slide produces exactly one confirmed identifier", async () => {
    const receipt = { success_count: 1, failure_count: 0, results: [{ slide_ids: ["id"] }] };
    const { ctx, request } = client(ok(receipt), ok({ ...receipt, results: [{ slide_ids: ["id", "other"] }] }));
    const input = { presentation_id: "slides", title: "", text: "" };
    expect(await appendSlide(ctx, input)).toMatchObject({ slide_id: "id" });
    await expect(appendSlide(ctx, input)).rejects.toThrow(/did not confirm/);
    expect(request).toHaveBeenCalledTimes(2);
  });
});
