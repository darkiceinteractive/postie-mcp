import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";

const client = (ctx: ToolCtx) => { if (!ctx.graph) throw new ToolError("Microsoft account required"); return ctx.graph; };
const item = (id: string) => `drive/items/${encodeURIComponent(id)}`;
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

export async function exportPresentation(ctx: ToolCtx, id: string, format: "pdf" | "original") {
  const budget = ctx.callBudget ?? 0;
  if (budget < 2) throw new ToolError("Request budget exceeded");
  const meta = await client(ctx).downloadMetadata(item(id), budget);
  requirePresentation(meta);
  const result = await client(ctx).download(`${item(id)}/content${format === "pdf" ? "?format=pdf" : ""}`, budget - 1);
  return { presentation_id: id, format, ...result };
}
