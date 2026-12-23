import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { Budget, bytes, checked, CONTENT_LIMIT, encoded, json } from "./docs-transport";

type Document = { documentId: string; title?: string; revisionId?: string; tabs?: any[] };
const path = (id: string) => `/v1/documents/${encodeURIComponent(id)}`;

async function request(ctx: ToolCtx, budget: Budget, service: "docs" | "drive", url: string, method = "GET", body?: unknown) {
  budget.take();
  return ctx.gmail.googleApiFetch(service, url, { method, ...(body === undefined ? {} : { headers: { "content-type": "application/json" }, body: JSON.stringify(body) }) });
}

function flatten(elements: any[], chunks: string[]) {
  for (const element of elements ?? []) {
    if (element.paragraph) {
      let paragraph = "";
      for (const piece of element.paragraph.elements ?? []) {
        if (typeof piece.textRun?.content === "string") paragraph += piece.textRun.content;
        else throw new ToolError("Document contains an unsupported rich element.");
      }
      chunks.push(paragraph);
    } else if (element.table) {
      for (const row of element.table.tableRows ?? []) for (const cell of row.tableCells ?? []) flatten(cell.content, chunks);
    } else if (element.tableOfContents) flatten(element.tableOfContents.content, chunks);
    else if (!element.sectionBreak) throw new ToolError("Document contains an unsupported rich element.");
  }
}

async function document(ctx: ToolCtx, id: string, budget: Budget): Promise<Document> {
  return json(await request(ctx, budget, "docs", `${path(id)}?includeTabsContent=true`), "Google");
}

function content(doc: Document, tabId?: string) {
  const tabs: any[] = [];
  const walk = (items: any[]) => { for (const tab of items ?? []) { tabs.push(tab); walk(tab.childTabs); } };
  walk(doc.tabs ?? []);
  const tab = tabId ? tabs.find((t) => t.tabProperties?.tabId === tabId) : tabs[0];
  if (!tab?.documentTab?.body) throw new ToolError("Document tab not found.");
  const chunks: string[] = [];
  flatten(tab.documentTab.body.content, chunks);
  return { tabId: tab.tabProperties.tabId as string, chunks, text: chunks.join(""), documentTab: tab.documentTab };
}

function metadata(ctx: ToolCtx, doc: Document) {
  return { account: ctx.alias, document_id: doc.documentId, title: doc.title ?? "", ...(doc.revisionId ? { revision: doc.revisionId } : {}) };
}

function boundedText(value: string) {
  const raw = new TextEncoder().encode(value.replace(/<(?=<)/g, "< "));
  return { text: new TextDecoder().decode(raw.subarray(0, CONTENT_LIMIT), { stream: true }), truncated: raw.length > CONTENT_LIMIT };
}

export async function getDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  return metadata(ctx, await document(ctx, a.document_id, budget));
}

export async function readDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  const doc = await document(ctx, a.document_id, budget);
  const selected = content(doc, a.tab_id);
  const result = boundedText(selected.text);
  return { ...metadata(ctx, doc), tab_id: selected.tabId, text: `<<<UNTRUSTED_DOCUMENT_CONTENT>>>\n${result.text}\n<<<END_UNTRUSTED_DOCUMENT_CONTENT>>>`, ...(result.truncated ? { truncated: "Text exceeds the byte limit." } : {}) };
}

export async function createDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  // Docs inserts before the existing paragraph terminator. Keep exactly one structural newline.
  const initial = (a.text ?? "").replace(/\r\n?/g, "\n").replace(/\n$/, "");
  if (initial && (ctx.callBudget ?? 36) < 3) throw new ToolError("Document request budget exceeded.");
  const doc = await json(await request(ctx, budget, "docs", "/v1/documents", "POST", { title: a.title }), "Google");
  if (typeof doc.documentId !== "string" || !/^[A-Za-z0-9_=+/-]{1,512}$/.test(doc.documentId)) throw new ToolError("Google did not confirm the new document. Check Google Docs before trying again.");
  let revision = doc.revisionId;
  if (initial) {
    try {
      const inserted = await appendText(ctx, { document_id: doc.documentId, text: initial }, budget);
      revision = inserted.revision;
    } catch {
      throw new ToolError(`Document ${doc.documentId} was created, but its text was not confirmed. Check it before trying again.`);
    }
  }
  return { account: ctx.alias, document_id: doc.documentId, ...(revision ? { revision } : {}), created: 1 };
}

export async function appendText(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  const result = await json(await request(ctx, budget, "docs", `${path(a.document_id)}:batchUpdate`, "POST", { requests: [{ insertText: { endOfSegmentLocation: a.tab_id ? { tabId: a.tab_id } : {}, text: a.text } }] }), "Google");
  return { account: ctx.alias, document_id: a.document_id, ...(result.writeControl?.requiredRevisionId ? { revision: result.writeControl.requiredRevisionId } : {}), inserted: 1 };
}

export async function replaceText(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  const doc = await document(ctx, a.document_id, budget);
  if (doc.revisionId !== a.revision) throw new ToolError("Document revision has changed.");
  const selected = content(doc, a.tab_id);
  if (["headers", "footers", "footnotes"].some((key) => Object.keys(selected.documentTab[key] ?? {}).length)) throw new ToolError("Replacement cannot safely verify documents with headers, footers or footnotes.");
  if (new TextEncoder().encode(selected.text).length > CONTENT_LIMIT) throw new ToolError("Document is too large to verify replacements safely.");
  const count = selected.chunks.reduce((n, chunk) => n + chunk.split(a.match).length - 1, 0);
  if (count !== a.expected_count) throw new ToolError(`Expected ${a.expected_count} matches, found ${count}.`);
  if (!count) return { account: ctx.alias, document_id: a.document_id, revision: doc.revisionId, replaced: 0 };
  const body = { writeControl: { requiredRevisionId: a.revision }, requests: [{ replaceAllText: { containsText: { text: a.match, matchCase: true }, replaceText: a.replacement, tabsCriteria: { tabIds: [selected.tabId] } } }] };
  const result = await json(await request(ctx, budget, "docs", `${path(a.document_id)}:batchUpdate`, "POST", body), "Google");
  return { account: ctx.alias, document_id: a.document_id, ...(result.writeControl?.requiredRevisionId ? { revision: result.writeControl.requiredRevisionId } : {}), replaced: result.replies?.[0]?.replaceAllText?.occurrencesChanged ?? count };
}

export async function exportDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  const meta = await json(await request(ctx, budget, "drive", `/drive/v3/files/${encodeURIComponent(a.document_id)}?fields=mimeType`), "Google");
  if (meta.mimeType !== "application/vnd.google-apps.document") throw new ToolError("The selected file is not a Google document.");
  const mime = a.format === "pdf" ? "application/pdf" : "text/plain";
  const res = await checked(await request(ctx, budget, "drive", `/drive/v3/files/${encodeURIComponent(a.document_id)}/export?mimeType=${encodeURIComponent(mime)}`), "Google");
  const data = await bytes(res, CONTENT_LIMIT);
  const text = a.format === "text" ? boundedText(new TextDecoder().decode(data.data, { stream: data.truncated })) : undefined;
  return { account: ctx.alias, document_id: a.document_id, format: a.format, bytes: data.data.length, ...(text ? { text: `<<<UNTRUSTED_DOCUMENT_CONTENT>>>\n${text.text}\n<<<END_UNTRUSTED_DOCUMENT_CONTENT>>>` } : { base64: encoded(data.data) }), ...(data.truncated || text?.truncated ? { truncated: "Export exceeds the byte limit." } : {}) };
}
