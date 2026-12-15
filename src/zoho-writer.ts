import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { CONTENT_LIMIT, encoded } from "./docs-transport";
import { documentText } from "./office-read";
import type { ZohoBinary } from "./zoho-client";

// Writer documents all four together for metadata, download and creation.
export const scopes = ["ZohoWriter.documentEditor.ALL", "WorkDrive.files.ALL", "WorkDrive.organization.ALL", "WorkDrive.workspace.ALL"];

type Target = { document_id: string; tab_id?: string };
type RecordInfo = { document_id?: unknown; document_name?: unknown; type?: unknown };
function client(ctx: ToolCtx) {
  if (!ctx.zoho) throw new ToolError("A Zoho Writer account is required.");
  return ctx.zoho;
}
function validId(id: unknown): id is string {
  return typeof id === "string" && /^[A-Za-z0-9_-]{1,256}$/.test(id);
}
export async function getDocument(ctx: ToolCtx, a: Target) {
  if (!validId(a.document_id)) throw new ToolError("Invalid Writer document identifier.");
  const doc = await client(ctx).request<RecordInfo>("writer", "GET", `/documents/${a.document_id}`);
  if (doc.document_id !== a.document_id || doc.type !== "document" || typeof doc.document_name !== "string") {
    throw new ToolError("Writer did not return the requested document.");
  }
  return { account: ctx.alias, document_id: doc.document_id, title: doc.document_name.slice(0, 1024) };
}
export async function createDocument(ctx: ToolCtx, a: { title: string; text?: string }) {
  const multipart = new FormData();
  if (a.title) multipart.set("filename", a.title);
  if (a.text) multipart.set("text", a.text);
  const doc = await client(ctx).request<RecordInfo>("writer", "POST", "/documents", { multipart, once: true });
  if (!validId(doc.document_id) || doc.type !== "document") {
    throw new ToolError("Writer did not confirm the new document. Check Writer before trying again.");
  }
  return { account: ctx.alias, document_id: doc.document_id, created: 1 };
}
async function download(ctx: ToolCtx, a: Target, format: "txt" | "pdf") {
  if (a.tab_id) throw new ToolError("Writer documents do not support Google document tabs.");
  if ((ctx.callBudget ?? 36) < 3) throw new ToolError("Document request budget exceeded.");
  const meta = await getDocument(ctx, a);
  const file = await client(ctx).request<ZohoBinary>("writer", "GET", `/download/${a.document_id}`, {
    query: { format }, binary: true, maxBytes: CONTENT_LIMIT, retryOnThrottle: false,
  });
  const mime = file.type.split(";")[0].trim().toLowerCase();
  if (mime !== "application/octet-stream" && mime !== (format === "txt" ? "text/plain" : "application/pdf")) {
    throw new ToolError("Writer returned an unexpected file type.");
  }
  return { meta, data: new Uint8Array(file.bytes) };
}
export async function readDocument(ctx: ToolCtx, a: Target) {
  const { meta, data } = await download(ctx, a, "txt");
  const text = documentText(new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(data));
  return { ...meta, bytes: text.bytes, text: text.wrapped, ...(text.truncated ? { truncated: "Text exceeds the byte limit." } : {}) };
}
export async function exportDocument(ctx: ToolCtx, a: Target & { format: "pdf" | "text" }) {
  if (a.format === "text") return { ...await readDocument(ctx, a), format: "text" };
  const { meta, data } = await download(ctx, a, "pdf");
  if (new TextDecoder().decode(data.subarray(0, 5)) !== "%PDF-") throw new ToolError("Writer did not return a PDF.");
  return { ...meta, format: "pdf", bytes: data.length, base64: encoded(data) };
}
