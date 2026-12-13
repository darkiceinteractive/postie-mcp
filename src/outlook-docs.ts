import { providerFetch, validTransferUrl } from "./provider-fetch";
import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { Budget, bytes, checked, CONTENT_LIMIT, encoded, json } from "./docs-transport";

const wordTypes = new Set([
  "application/msword",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.template",
  "application/vnd.ms-word.document.macroenabled.12",
  "application/vnd.ms-word.template.macroenabled.12",
]);

function requireWord(meta: { name?: unknown; file?: { mimeType?: unknown } }) {
  if (typeof meta.file?.mimeType !== "string" || !wordTypes.has(meta.file.mimeType.toLowerCase()) ||
      typeof meta.name !== "string" || !/\.(doc|docx|docm|dot|dotx|dotm)$/i.test(meta.name)) {
    throw new ToolError("The selected file is not a Word document.");
  }
}

function client(ctx: ToolCtx) {
  if (!ctx.graph) throw new ToolError("Microsoft documents are unavailable for this account.");
  return ctx.graph;
}

export async function getDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  budget.take();
  const doc = await json(await client(ctx).graphFetch(`drive/items/${encodeURIComponent(a.document_id)}?$select=id,name,eTag,webUrl,file`), "Microsoft");
  requireWord(doc);
  return { account: ctx.alias, document_id: doc.id, title: doc.name ?? "", ...(doc.eTag ? { revision: doc.eTag } : {}), ...(doc.webUrl ? { web_link: doc.webUrl } : {}) };
}

export async function exportDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  if (a.format !== "pdf") throw new ToolError("Microsoft document export supports PDF only.");
  budget.take();
  const meta = await json(await client(ctx).graphFetch(`drive/items/${encodeURIComponent(a.document_id)}?$select=name,file`), "Microsoft");
  requireWord(meta);
  budget.take();
  let response = await client(ctx).graphFetch(`drive/items/${encodeURIComponent(a.document_id)}/content?format=pdf`);
  if (response.status === 302) {
    const location = response.headers.get("location");
    await response.body?.cancel();
    let url: URL;
    try { url = new URL(location ?? ""); } catch { throw new ToolError("Microsoft returned an invalid download link."); }
    if (!validTransferUrl(client(ctx).demoMode, url, "download")) throw new ToolError("Microsoft returned an invalid download link.");
    budget.take();
    response = await providerFetch({ DEMO_MODE: client(ctx).demoMode ? "1" : undefined }, url, { redirect: "manual" });
  }
  const data = await bytes(await checked(response, "Microsoft"), CONTENT_LIMIT);
  return { account: ctx.alias, document_id: a.document_id, format: "pdf", bytes: data.data.length, base64: encoded(data.data), ...(data.truncated ? { truncated: "Export exceeds the byte limit." } : {}) };
}
