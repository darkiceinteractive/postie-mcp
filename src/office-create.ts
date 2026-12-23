import { providerFetch, validTransferUrl } from "./provider-fetch";
import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { Budget, json } from "./docs-transport";
import { officeTemplate } from "./office-templates";
import { OfficeZip } from "./office-zip";
import { appendWordText } from "./office-text-edit";

export async function createOfficeFile(ctx: ToolCtx, title: string, kind: "word" | "presentation", text?: string) {
  if (!ctx.graph) throw new ToolError("Microsoft files are unavailable for this account.");
  if (!title.trim() || /[\\/"*:<>?|\u0000-\u001f]/.test(title) || /[. ]$/.test(title)) throw new ToolError("Title contains characters not supported by OneDrive.");
  const extension = kind === "word" ? ".docx" : ".pptx";
  const filename = title.toLowerCase().endsWith(extension) ? title : title + extension;
  if ((ctx.callBudget ?? 36) < 3) throw new ToolError("Document request budget exceeded.");
  let data = officeTemplate(kind);
  if (text) {
    if (kind !== "word") throw new ToolError("Initial text is only supported for Word documents.");
    const zip = new OfficeZip(data), part = "word/document.xml";
    const xml = (await zip.text(part)).replace("<w:body><w:p/>", "<w:body>");
    const normalized = text.replace(/\r\n?/g, "\n");
    data = zip.rewrite(new Map([[part, appendWordText(xml, normalized.endsWith("\n") ? normalized.slice(0, -1) : normalized)]]));
  }
  const created = await uploadOfficeFile(ctx, `drive/root:/${encodeURIComponent(filename)}:`, data);
  return { ...created, title: created.title ?? filename };
}

export async function uploadOfficeFile(ctx: ToolCtx, path: string, data: Uint8Array, revision?: string) {
  if (!ctx.graph) throw new ToolError("Microsoft files are unavailable for this account.");
  const budget = new Budget(ctx.callBudget);
  budget.take();
  const opened = await ctx.graph.sheetsFetch(`${path}/createUploadSession`, {
    method: "POST", headers: { "content-type": "application/json", ...(revision && { "if-match": revision }) },
    // Saving over an item conflicts with that item's own name, so only a new file may use "fail". if-match keeps a replace safe.
    body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": revision ? "replace" : "fail" } }),
  });
  if (opened.status === 412 || opened.status === 409) {
    await opened.body?.cancel();
    throw new ToolError(revision ? "File revision changed. Read it again." : "A file with that name already exists.");
  }
  const session = await json(opened, "Microsoft");
  let url: URL;
  try { url = new URL(session.uploadUrl); } catch { throw new ToolError("Microsoft returned an invalid upload link."); }
  if (!validTransferUrl(ctx.graph.demoMode, url, "upload")) throw new ToolError("Microsoft returned an invalid upload link.");
  budget.take();
  const uncertain = revision ? "Microsoft did not confirm the edit. Read the file before retrying." : "Microsoft did not confirm creation. Check the destination before retrying.";
  let response: Response;
  try {
    response = await providerFetch({ DEMO_MODE: ctx.graph.demoMode ? "1" : undefined }, url, {
      method: "PUT", headers: { "content-length": String(data.length), "content-range": `bytes 0-${data.length - 1}/${data.length}` }, body: data, redirect: "manual",
    });
  } catch { throw new ToolError(uncertain); }
  if (revision && [409, 412].includes(response.status)) { await response.body?.cancel(); throw new ToolError("File revision changed. Read it again."); }
  if (response.status === 409) { await response.body?.cancel(); throw new ToolError("A file with that name already exists."); }
  let created: any;
  try { created = await json(response, "Microsoft"); }
  catch { throw new ToolError(uncertain); }
  if ((response.status !== 200 && response.status !== 201) || typeof created.id !== "string" || !created.id.trim()) throw new ToolError(uncertain);
  return { id: created.id as string, title: typeof created.name === "string" ? created.name : undefined, ...(typeof created.eTag === "string" && created.eTag ? { revision: created.eTag } : {}) };
}
