import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { Budget, bytes, checked, CONTENT_LIMIT, encoded, json } from "./docs-transport";

function client(ctx: ToolCtx) {
  if (!ctx.graph) throw new ToolError("Microsoft documents are unavailable for this account.");
  return ctx.graph;
}

export async function getDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  budget.take();
  const doc = await json(await client(ctx).graphFetch(`drive/items/${encodeURIComponent(a.document_id)}?$select=id,name,eTag,webUrl`), "Microsoft");
  return { account: ctx.alias, document_id: doc.id, title: doc.name ?? "", ...(doc.eTag ? { revision: doc.eTag } : {}), ...(doc.webUrl ? { web_link: doc.webUrl } : {}) };
}

export async function exportDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  if (a.format !== "pdf") throw new ToolError("Microsoft document export supports PDF only.");
  budget.take();
  let response = await client(ctx).graphFetch(`drive/items/${encodeURIComponent(a.document_id)}/content?format=pdf`);
  if (response.status === 302) {
    const location = response.headers.get("location");
    await response.body?.cancel();
    let url: URL;
    try { url = new URL(location ?? ""); } catch { throw new ToolError("Microsoft returned an invalid download link."); }
    if (url.protocol !== "https:" || url.username || url.password) throw new ToolError("Microsoft returned an invalid download link.");
    budget.take();
    response = await fetch(url, { redirect: "manual" });
  }
  const data = await bytes(await checked(response, "Microsoft"), CONTENT_LIMIT);
  return { account: ctx.alias, document_id: a.document_id, format: "pdf", bytes: data.data.length, base64: encoded(data.data), ...(data.truncated ? { truncated: "Export exceeds the byte limit." } : {}) };
}
