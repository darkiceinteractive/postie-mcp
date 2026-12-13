import { providerFetch, validTransferUrl } from "./provider-fetch";
import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { Budget, json } from "./docs-transport";
import { officeTemplate } from "./office-templates";

export async function createOfficeFile(ctx: ToolCtx, title: string, kind: "word" | "presentation") {
  if (!ctx.graph) throw new ToolError("Microsoft files are unavailable for this account.");
  if (!title.trim() || /[\\/"*:<>?|\u0000-\u001f]/.test(title) || /[. ]$/.test(title)) throw new ToolError("Title contains characters not supported by OneDrive.");
  const extension = kind === "word" ? ".docx" : ".pptx";
  const filename = title.toLowerCase().endsWith(extension) ? title : title + extension;
  if ((ctx.callBudget ?? 36) < 3) throw new ToolError("Document request budget exceeded.");
  const budget = new Budget(ctx.callBudget);
  budget.take();
  const session = await json(await ctx.graph.sheetsFetch(`drive/root:/${encodeURIComponent(filename)}:/createUploadSession`, {
    method: "POST", headers: { "content-type": "application/json" },
    body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "fail" } }),
  }), "Microsoft");
  let url: URL;
  try { url = new URL(session.uploadUrl); } catch { throw new ToolError("Microsoft returned an invalid upload link."); }
  if (!validTransferUrl(ctx.graph.demoMode, url, "upload")) throw new ToolError("Microsoft returned an invalid upload link.");
  const data = officeTemplate(kind);
  budget.take();
  let response: Response;
  try {
    response = await providerFetch({ DEMO_MODE: ctx.graph.demoMode ? "1" : undefined }, url, {
      method: "PUT", headers: { "content-length": String(data.length), "content-range": `bytes 0-${data.length - 1}/${data.length}` }, body: data, redirect: "manual",
    });
  } catch { throw new ToolError("Microsoft did not confirm creation. Check the destination before retrying."); }
  if (response.status === 409) { await response.body?.cancel(); throw new ToolError("A file with that name already exists."); }
  let created: any;
  try { created = await json(response, "Microsoft"); }
  catch { throw new ToolError("Microsoft did not confirm creation. Check the destination before retrying."); }
  if ((response.status !== 200 && response.status !== 201) || typeof created.id !== "string" || !created.id.trim()) throw new ToolError("Microsoft did not confirm creation. Check the destination before retrying.");
  return { id: created.id as string, title: typeof created.name === "string" ? created.name : filename, ...(typeof created.eTag === "string" && created.eTag ? { revision: created.eTag } : {}) };
}
