import { afterEach, expect, it, vi } from "vitest";
import { GraphClient } from "../src/graph";
import { appendText, replaceText } from "../src/outlook-docs";
import { TOOL_BY_NAME } from "../src/tools";
import { officeTemplate } from "../src/office-templates";
import { OfficeZip } from "../src/office-zip";
import { encoded } from "../src/docs-transport";
import type { ToolCtx } from "../src/tools";

const file = { id: "item", name: "Test.docx", eTag: '"one"', file: { mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } };
const args = { document_id: file.id, text: "Before" };
function setup(meta: object = file, content = officeTemplate("word")) {
  const graph = {
    graphFetch: vi.fn(async () => Response.json(meta)),
    env: {},
    transfer: GraphClient.prototype.transfer,
    sheetsFetch: vi.fn(async () => Response.json({ uploadUrl: "https://upload.test/session" })),
    download: vi.fn(async () => ({ base64: encoded(content), truncated: false })),
  };
  const upload = vi.fn(async () => Response.json({ id: file.id, eTag: '"two"' }));
  vi.stubGlobal("fetch", upload);
  return { ctx: { graph, alias: "example", callBudget: 36 } as unknown as ToolCtx, graph, upload };
}

afterEach(() => vi.unstubAllGlobals());

it.each([{ id: "another" }, { eTag: "*" }, { eTag: 'W/"weak"' }, { eTag: undefined }, { name: "Test.docm" }, { file: { mimeType: "text/plain" } }])("refuses ambiguous metadata before download %#", async bad => {
  const { ctx, graph } = setup({ ...file, ...bad });
  await expect(appendText(ctx, args)).rejects.toThrow();
  expect(graph.download).not.toHaveBeenCalled();
  expect(graph.sheetsFetch).not.toHaveBeenCalled();
});

it("refuses an inactive document part", async () => {
  const zip = new OfficeZip(officeTemplate("word"));
  const part = "_rels/.rels";
  const rels = (await zip.text(part)).replace("word/document.xml", "word/other.xml");
  const { ctx, graph } = setup(file, zip.rewrite(new Map([[part, rels]])));
  await expect(appendText(ctx, args)).rejects.toThrow(/location/);
  expect(graph.sheetsFetch).not.toHaveBeenCalled();
});

it("checks the requested match count and avoids empty uploads", async () => {
  const { ctx, graph } = setup();
  const replace = { ...args, revision: file.eTag, match: "missing", replacement: "new", expected_count: 1 };
  await expect(replaceText(ctx, replace)).rejects.toThrow(/Expected 1/);
  expect(await replaceText(ctx, { ...replace, expected_count: 0 })).toMatchObject({ replaced: 0, revision: file.eTag });
  expect(graph.sheetsFetch).not.toHaveBeenCalled();
});

it("never sends bytes after a version conflict or a bad session URL", async () => {
  const { ctx, graph, upload } = setup();
  graph.sheetsFetch.mockResolvedValueOnce(new Response(null, { status: 412 }));
  await expect(appendText(ctx, args)).rejects.toThrow(/revision/);
  graph.sheetsFetch.mockResolvedValueOnce(Response.json({ uploadUrl: "http://upload.test/session" }));
  await expect(appendText(ctx, args)).rejects.toThrow(/upload link/);
  expect(upload).not.toHaveBeenCalled();
});

it("does not replay an indeterminate upload or accept a different id or stale version", async () => {
  const { ctx, graph, upload } = setup();
  upload.mockRejectedValueOnce(new Error("interrupted")).mockResolvedValueOnce(Response.json({ id: "other", eTag: '"two"' })).mockResolvedValueOnce(Response.json(file));
  for (let n = 1; n <= 3; n++) {
    await expect(appendText(ctx, args)).rejects.toThrow(/before retrying/);
    expect(graph.sheetsFetch).toHaveBeenCalledTimes(n);
    expect(upload).toHaveBeenCalledTimes(n);
  }
});

it("accepts OneDrive item ids containing an exclamation mark on both Office routes", () => {
  const common = { account: "example" };
  expect(TOOL_BY_NAME.get("read_document")!.input.safeParse({ ...common, document_id: "drive!12" }).success).toBe(true);
  expect(TOOL_BY_NAME.get("read_slides")!.input.safeParse({ ...common, presentation_id: "drive!34" }).success).toBe(true);
});
