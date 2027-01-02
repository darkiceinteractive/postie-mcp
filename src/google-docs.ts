import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";
import { Budget, bytes, checked, CONTENT_LIMIT, encoded, json, TooLargeError } from "./docs-transport";

type Document = { documentId: string; title?: string; revisionId?: string; tabs?: any[] };
const path = (id: string) => `/v1/documents/${encodeURIComponent(id)}`;

async function request(ctx: ToolCtx, budget: Budget, service: "docs" | "drive", url: string, method = "GET", body?: unknown) {
  budget.take();
  return ctx.gmail.googleApiFetch(service, url, { method, ...(body === undefined ? {} : { headers: { "content-type": "application/json" }, body: JSON.stringify(body) }) });
}

const PLACEHOLDERS = {
  inlineObjectElement: "[image]", person: "[person]", richLink: "[link]", dateElement: "[date]", footnoteReference: "[footnote]",
  horizontalRule: "[horizontal rule]", pageBreak: "[page break]", columnBreak: "[column break]", equation: "[equation]", autoText: "[auto text]",
};
const MAX_TABS = 50;
const MAX_TAB_TITLE = 200;

// The words a chip displays. They are not text runs, but a replacement might still reach them.
const chipText = (piece: any): string[] => [
  piece.person?.personProperties?.name, piece.person?.personProperties?.email,
  piece.richLink?.richLinkProperties?.title, piece.dateElement?.dateElementProperties?.displayText,
].filter((value) => typeof value === "string" && value);

// `shown` is what a read returns. `runs` is the real text, split wherever something that is not text sits.
// `chips[i]` holds the words shown by the item between runs[i] and runs[i + 1].
type Paragraph = { shown: string; runs: string[]; chips: string[][] };

function flatten(elements: any[], paragraphs: Paragraph[]) {
  for (const element of elements ?? []) {
    if (element.paragraph) {
      let shown = "";
      const runs = [""];
      const chips: string[][] = [];
      for (const piece of element.paragraph.elements ?? []) {
        if (typeof piece.textRun?.content === "string") {
          shown += piece.textRun.content;
          runs[runs.length - 1] += piece.textRun.content;
        } else {
          shown += Object.entries(PLACEHOLDERS).find(([kind]) => piece[kind])?.[1] ?? "[item]";
          runs.push("");
          chips.push(chipText(piece));
        }
      }
      paragraphs.push({ shown, runs, chips });
    } else if (element.table) {
      for (const row of element.table.tableRows ?? []) for (const cell of row.tableCells ?? []) flatten(cell.content, paragraphs);
    } else if (element.tableOfContents) flatten(element.tableOfContents.content, paragraphs);
    else if (!element.sectionBreak) throw new ToolError("Document contains an unsupported rich element.");
  }
}

async function document(ctx: ToolCtx, id: string, budget: Budget): Promise<Document> {
  return json(await request(ctx, budget, "docs", `${path(id)}?includeTabsContent=true`), "Google");
}

function allTabs(doc: Document) {
  const tabs: any[] = [];
  const walk = (items: any[]) => { for (const tab of items ?? []) { tabs.push(tab); walk(tab.childTabs); } };
  walk(doc.tabs ?? []);
  return tabs;
}

function findTab(doc: Document, tabId?: string) {
  const tabs = allTabs(doc);
  const tab = tabId ? tabs.find((t) => t.tabProperties?.tabId === tabId) : tabs[0];
  if (!tab?.documentTab?.body) throw new ToolError("Document tab not found.");
  return tab;
}

function content(doc: Document, tabId?: string) {
  const tab = findTab(doc, tabId);
  const paragraphs: Paragraph[] = [];
  flatten(tab.documentTab.body.content, paragraphs);
  return { tabId: tab.tabProperties.tabId as string, paragraphs, text: paragraphs.map((p) => p.shown).join(""), documentTab: tab.documentTab };
}

// Said only when there is more than one tab, so a reader knows what one read covers.
function tabList(ctx: ToolCtx, doc: Document) {
  const tabs = allTabs(doc);
  if (tabs.length < 2) return undefined;
  return {
    count: tabs.length,
    fields: {
      tabs: tabs.slice(0, MAX_TABS).map((t) => ({ id: t.tabProperties?.tabId as string, title: untrusted(ctx.alias, doc.documentId, String(t.tabProperties?.title ?? "").slice(0, MAX_TAB_TITLE)) })),
      ...(tabs.length > MAX_TABS ? { tabs_truncated: true } : {}),
    },
  };
}

function metadata(ctx: ToolCtx, doc: Document) {
  return { account: ctx.alias, document_id: doc.documentId, title: doc.title ?? "", ...(doc.revisionId ? { revision: doc.revisionId } : {}) };
}

function boundedText(value: string) {
  const raw = new TextEncoder().encode(value.replace(/<(?=<)/g, "< "));
  return { text: new TextDecoder().decode(raw.subarray(0, CONTENT_LIMIT), { stream: true }), truncated: raw.length > CONTENT_LIMIT };
}

export async function getDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  const doc = await document(ctx, a.document_id, budget);
  const tabs = tabList(ctx, doc);
  return { ...metadata(ctx, doc), ...(tabs ? { ...tabs.fields, note: `This document has ${tabs.count} tabs. read_document reads one at a time: pass tab_id.` } : {}) };
}

export async function readDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  const doc = await document(ctx, a.document_id, budget);
  const selected = content(doc, a.tab_id);
  const result = boundedText(selected.text);
  const tabs = tabList(ctx, doc);
  const note = [
    tabs && `This document has ${tabs.count} tabs. text holds tab ${selected.tabId} only: pass tab_id to read another.`,
    selected.paragraphs.some((p) => p.runs.length > 1) && "Images, links and other items that are not text show as placeholders such as [image]. A copy of this text will not include them.",
  ].filter(Boolean).join(" ");
  return { ...metadata(ctx, doc), tab_id: selected.tabId, ...tabs?.fields, text: `<<<UNTRUSTED_DOCUMENT_CONTENT>>>\n${result.text}\n<<<END_UNTRUSTED_DOCUMENT_CONTENT>>>`, ...(note ? { note } : {}), ...(result.truncated ? { truncated: "Text exceeds the byte limit." } : {}) };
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
      const inserted = await insertText(ctx, { document_id: doc.documentId, text: initial }, budget);
      revision = inserted.revision;
    } catch {
      throw new ToolError(`Document ${doc.documentId} was created, but its text was not confirmed. Check it before trying again.`);
    }
  }
  return { account: ctx.alias, document_id: doc.documentId, ...(revision ? { revision } : {}), created: 1 };
}

export async function appendText(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  let { text } = a;
  if (!/^[\r\n]/.test(text)) {
    // A document too large to read back is taken to hold text already.
    const doc = await document(ctx, a.document_id, budget).catch((e) => {
      if (e instanceof TooLargeError) return undefined;
      throw e;
    });
    // The insert goes inside the last paragraph, so one that already holds something needs a break first.
    const last = doc && findTab(doc, a.tab_id).documentTab.body.content?.at(-1)?.paragraph;
    if (!doc || last?.elements?.some((e: any) => e.textRun?.content !== "\n")) text = `\n${text}`;
  }
  return insertText(ctx, { ...a, text }, budget);
}

async function insertText(ctx: ToolCtx, a: any, budget: Budget) {
  const result = await json(await request(ctx, budget, "docs", `${path(a.document_id)}:batchUpdate`, "POST", { requests: [{ insertText: { endOfSegmentLocation: a.tab_id ? { tabId: a.tab_id } : {}, text: a.text } }] }), "Google");
  return { account: ctx.alias, document_id: a.document_id, ...(result.writeControl?.requiredRevisionId ? { revision: result.writeControl.requiredRevisionId } : {}), inserted: 1 };
}

export async function replaceText(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  const doc = await document(ctx, a.document_id, budget);
  if (doc.revisionId !== a.revision) throw new ToolError("Document revision has changed.");
  const selected = content(doc, a.tab_id);
  if (["headers", "footers", "footnotes"].some((key) => Object.keys(selected.documentTab[key] ?? {}).length)) throw new ToolError("Replacement cannot safely verify documents with headers, footers or footnotes.");
  if (new TextEncoder().encode(selected.text).length > CONTENT_LIMIT) throw new ToolError("Document is too large to verify replacements safely.");
  const count = selected.paragraphs.reduce((n, p) => n + p.runs.reduce((m, run) => m + run.split(a.match).length - 1, 0), 0);
  // A match that appears only when the item between two runs is skipped could take that item with it.
  const across = selected.paragraphs.some(({ runs }) => {
    const joined = runs.join("");
    let at = 0;
    return runs.slice(0, -1).some((run) => {
      at += run.length;
      return joined.slice(Math.max(0, at - a.match.length + 1), at + a.match.length - 1).includes(a.match);
    });
  });
  if (across) throw new ToolError("The text to replace runs across an image or other item that is not text. Choose text on one side of it.");
  const edge = a.match.length - 1;
  const inChip = selected.paragraphs.some(({ runs, chips }) => chips.some((words, i) =>
    words.some((word) => `${runs[i].slice(Math.max(0, runs[i].length - edge))}${word}${runs[i + 1].slice(0, edge)}`.includes(a.match))));
  if (inChip) throw new ToolError("The text to replace also appears in a date, person or link chip, which a replacement could change. Choose more specific text, or make the change in Google Docs.");
  if (count !== a.expected_count) throw new ToolError(`Expected ${a.expected_count} matches, found ${count}.`);
  if (!count) return { account: ctx.alias, document_id: a.document_id, revision: doc.revisionId, replaced: 0 };
  const body = { writeControl: { requiredRevisionId: a.revision }, requests: [{ replaceAllText: { containsText: { text: a.match, matchCase: true }, replaceText: a.replacement, tabsCriteria: { tabIds: [selected.tabId] } } }] };
  const result = await json(await request(ctx, budget, "docs", `${path(a.document_id)}:batchUpdate`, "POST", body), "Google");
  return { account: ctx.alias, document_id: a.document_id, ...(result.writeControl?.requiredRevisionId ? { revision: result.writeControl.requiredRevisionId } : {}), replaced: result.replies?.[0]?.replaceAllText?.occurrencesChanged ?? count };
}

export async function exportDocument(ctx: ToolCtx, a: any, budget = new Budget(ctx.callBudget)) {
  const meta = await json(await request(ctx, budget, "drive", `/drive/v3/files/${encodeURIComponent(a.document_id)}?fields=mimeType&supportsAllDrives=true`), "Google");
  if (meta.mimeType !== "application/vnd.google-apps.document") throw new ToolError("The selected file is not a Google document.");
  const mime = a.format === "pdf" ? "application/pdf" : "text/plain";
  const res = await checked(await request(ctx, budget, "drive", `/drive/v3/files/${encodeURIComponent(a.document_id)}/export?mimeType=${encodeURIComponent(mime)}`), "Google");
  const data = await bytes(res, CONTENT_LIMIT);
  const text = a.format === "text" ? boundedText(new TextDecoder().decode(data.data, { stream: data.truncated })) : undefined;
  return { account: ctx.alias, document_id: a.document_id, format: a.format, bytes: data.data.length, ...(text ? { text: `<<<UNTRUSTED_DOCUMENT_CONTENT>>>\n${text.text}\n<<<END_UNTRUSTED_DOCUMENT_CONTENT>>>` } : { base64: encoded(data.data) }), ...(data.truncated || text?.truncated ? { truncated: "Export exceeds the byte limit." } : {}) };
}
