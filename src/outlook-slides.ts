import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";
import { createOfficeFile } from "./office-create";
import { editOfficeFile } from "./office-edit";
import { appendOfficeSlide, officeSlidePath } from "./office-slide-edit";
import { replaceOfficeText } from "./office-text-edit";
import { downloadedZip } from "./office-zip";
import { slideText } from "./office-read";

const client = (ctx: ToolCtx) => { if (!ctx.graph) throw new ToolError("Microsoft account required"); return ctx.graph; };
const item = (id: string) => `drive/items/${encodeURIComponent(id)}`;

export async function createPresentation(ctx: ToolCtx, title: string) {
  const created = await createOfficeFile(ctx, title, "presentation");
  return { presentation_id: created.id, title: created.title, ...(created.revision ? { revision: created.revision } : {}), count: 1 };
}
const presentationTypes = new Set([
  "application/vnd.ms-powerpoint",
  "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  "application/vnd.openxmlformats-officedocument.presentationml.slideshow",
  "application/vnd.openxmlformats-officedocument.presentationml.template",
  "application/vnd.ms-powerpoint.presentation.macroenabled.12",
  "application/vnd.ms-powerpoint.slideshow.macroenabled.12",
  "application/vnd.ms-powerpoint.template.macroenabled.12",
]);

function requirePresentation(meta: { name?: string; file?: { mimeType?: string } }) {
  if (typeof meta.file?.mimeType !== "string" || !presentationTypes.has(meta.file.mimeType.toLowerCase()) ||
      typeof meta.name !== "string" || !/\.(ppt|pptx|pptm|pps|ppsx|ppsm|pot|potx|potm)$/i.test(meta.name)) {
    throw new ToolError("The selected file is not a PowerPoint presentation.");
  }
}

export async function getPresentation(ctx: ToolCtx, id: string) {
  if ((ctx.callBudget ?? 0) < 3) throw new ToolError("Request budget exceeded");
  const data = await client(ctx).request<{ id: string; name?: string; webUrl?: string; eTag?: string; file?: { mimeType?: string } }>("GET", item(id), { query: { $select: "id,name,webUrl,eTag,file" } });
  requirePresentation(data);
  return { presentation_id: data.id, ...(data.name !== undefined && { title: untrusted(ctx.alias, id, data.name.slice(0, 2000)), ...(data.name.length > 2000 && { truncated: true }) }), ...(data.webUrl && { web_link: data.webUrl }), ...(data.eTag && { revision: data.eTag }) };
}

export async function readPresentation(ctx: ToolCtx, id: string, start: number, count: number) {
  if ((ctx.callBudget ?? 0) < 3) throw new ToolError("Request budget exceeded");
  const meta = await client(ctx).downloadMetadata(item(id), ctx.callBudget ?? 0);
  requirePresentation(meta);
  if (!/\.(pptx|pptm|ppsx|ppsm|potx|potm)$/i.test(meta.name ?? "")) throw new ToolError("Text extraction requires an OOXML PowerPoint file.");
  const parsed = await slideText(await downloadedZip(ctx, id), ctx.alias, start, count);
  return { presentation_id: id, ...parsed };
}

export async function exportPresentation(ctx: ToolCtx, id: string, format: "pdf" | "original") {
  const budget = ctx.callBudget ?? 0;
  if (budget < 2) throw new ToolError("Request budget exceeded");
  const meta = await client(ctx).downloadMetadata(item(id), budget);
  requirePresentation(meta);
  const result = await client(ctx).download(`${item(id)}/content${format === "pdf" ? "?format=pdf" : ""}`, budget - 1);
  return { presentation_id: id, format, ...result };
}

export async function appendSlide(ctx: ToolCtx, a: { presentation_id: string; title: string; text: string }) {
  return editOfficeFile(ctx, a.presentation_id, "presentation", undefined, async zip => {
    const { changes, slideId } = await appendOfficeSlide(zip, a.title, a.text);
    return { changes, result: { presentation_id: a.presentation_id, slide_id: slideId, count: 1 } };
  });
}

export async function replaceSlideText(ctx: ToolCtx, a: { presentation_id: string; revision: string; slide_id: string; find: string; replace: string }) {
  return editOfficeFile(ctx, a.presentation_id, "presentation", a.revision, async zip => {
    const part = await officeSlidePath(zip, a.slide_id);
    const { xml, count } = replaceOfficeText(await zip.text(part), "slide", a.find, a.replace);
    const changes = new Map<string, string>();
    if (count && a.find !== a.replace) changes.set(part, xml);
    return { changes, result: { presentation_id: a.presentation_id, slide_id: a.slide_id, replaced: changes.size ? count : 0 } };
  });
}
