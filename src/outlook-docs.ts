import { providerFetch, validTransferUrl } from "./provider-fetch";
import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { Budget, bytes, checked, CONTENT_LIMIT, encoded, json } from "./docs-transport";
import { createOfficeFile } from "./office-create";
import { editOfficeFile } from "./office-edit";
import { appendWordText, replaceOfficeText } from "./office-text-edit";
import { downloadedZip } from "./office-zip";
import { documentText, wordText } from "./office-read";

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

export async function createDocument(ctx: ToolCtx, a: any) {
  const created = await createOfficeFile(ctx, a.title, "word", a.text);
  return { account: ctx.alias, document_id: created.id, title: created.title, ...(created.revision ? { revision: created.revision } : {}), created: 1 };
}

export async function getDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  budget.take();
  const doc = await json(await client(ctx).graphFetch(`drive/items/${encodeURIComponent(a.document_id)}?$select=id,name,eTag,webUrl,file`), "Microsoft");
  requireWord(doc);
  return { account: ctx.alias, document_id: doc.id, title: doc.name ?? "", ...(doc.eTag ? { revision: doc.eTag } : {}), ...(doc.webUrl ? { web_link: doc.webUrl } : {}) };
}

export async function readDocument(ctx: ToolCtx, a: any) {
  if (a.tab_id) throw new ToolError("Microsoft Word documents do not support document tabs.");
  const meta = await getDocument(ctx, a);
  if (!/\.(docx|docm|dotx|dotm)$/i.test(meta.title)) throw new ToolError("Text extraction requires an OOXML Word file.");
  const parsed = documentText(await wordText(await downloadedZip(ctx, a.document_id)));
  return { ...meta, text: parsed.wrapped, note: "Extracted body text; headers, footers, notes and non-text objects are omitted.", ...(parsed.truncated ? { truncated: "Text exceeds the byte limit." } : {}) };
}

export async function exportDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  if (a.format === "text") {
    const doc = await readDocument(ctx, a);
    const inner = doc.text.slice("<<<UNTRUSTED_DOCUMENT_CONTENT>>>\n".length, -"\n<<<END_UNTRUSTED_DOCUMENT_CONTENT>>>".length);
    return { account: ctx.alias, document_id: a.document_id, format: "text", bytes: new TextEncoder().encode(inner).length, text: doc.text, note: doc.note, ...(doc.truncated ? { truncated: doc.truncated } : {}) };
  }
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

export async function appendText(ctx: ToolCtx, a: any) {
  if (a.tab_id) throw new ToolError("Microsoft Word documents do not support document tabs.");
  return editOfficeFile(ctx, a.document_id, "word", undefined, async zip => {
    const part = "word/document.xml";
    const xml = appendWordText(await zip.text(part), a.text);
    return { changes: new Map([[part, xml]]), result: { account: ctx.alias, document_id: a.document_id, appended: a.text.length } };
  });
}

export async function replaceText(ctx: ToolCtx, a: any) {
  if (a.tab_id) throw new ToolError("Microsoft Word documents do not support document tabs.");
  return editOfficeFile(ctx, a.document_id, "word", a.revision, async zip => {
    const part = "word/document.xml";
    const { xml, count } = replaceOfficeText(await zip.text(part), "word", a.match, a.replacement);
    if (count !== a.expected_count) throw new ToolError(`Expected ${a.expected_count} matches, found ${count}.`);
    const changes = new Map<string, string>();
    if (count && a.match !== a.replacement) changes.set(part, xml);
    return { changes, result: { account: ctx.alias, document_id: a.document_id, replaced: changes.size ? count : 0 } };
  });
}
