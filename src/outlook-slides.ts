import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";

const client = (ctx: ToolCtx) => { if (!ctx.graph) throw new ToolError("Microsoft account required"); return ctx.graph; };
const item = (id: string) => `drive/items/${encodeURIComponent(id)}`;

export async function getPresentation(ctx: ToolCtx, id: string) {
  if ((ctx.callBudget ?? 0) < 3) throw new ToolError("Request budget exceeded");
  const data = await client(ctx).request<{ id: string; name?: string; webUrl?: string; eTag?: string }>("GET", item(id), { query: { $select: "id,name,webUrl,eTag" } });
  return { presentation_id: data.id, ...(data.name !== undefined && { title: data.name }), ...(data.webUrl && { web_link: data.webUrl }), ...(data.eTag && { revision: data.eTag }) };
}

export async function exportPresentation(ctx: ToolCtx, id: string, format: "pdf" | "original") {
  const result = await client(ctx).download(`${item(id)}/content${format === "pdf" ? "?format=pdf" : ""}`, ctx.callBudget ?? 0);
  return { presentation_id: id, format, ...result };
}
