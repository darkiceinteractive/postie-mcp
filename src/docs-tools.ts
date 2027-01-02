import { z } from "zod";
import type { Area } from "./areas";
import type { ToolDef } from "./tools";
import * as google from "./google-docs";
import * as microsoft from "./outlook-docs";
import * as writer from "./zoho-writer";
import type { Provider } from "./mail-tools";

const writerAccess = {
  zohoScope: writer.scopes[0],
  requiredScopes: (provider: Provider) => provider === "zoho" ? writer.scopes.slice(1) : [],
};

export const DOCS_SCOPES = {
  read: "https://www.googleapis.com/auth/documents.readonly",
  edit: "https://www.googleapis.com/auth/documents",
  export: "https://www.googleapis.com/auth/drive.readonly",
  microsoft: "Files.Read",
  microsoftEdit: "Files.ReadWrite",
} as const;

const account = z.string().min(1);
const id = z.string().regex(/^[A-Za-z0-9_=+!/-]{1,512}$/);
const documentInput = { account, document_id: id };
// Google's tab ids have dots, as in t.0. They travel only in request bodies, never in a path.
const tab_id = z.string().regex(/^[A-Za-z0-9._-]{1,128}$/).optional();

export const DOCS_TOOLS: ToolDef[] = [
  { name: "get_document", title: "Get document", group: "docs", scope: DOCS_SCOPES.read, msScope: DOCS_SCOPES.microsoft, readOnly: true, description: "Get document metadata.", input: z.object(documentInput), handler: google.getDocument, outlook: microsoft.getDocument, ...writerAccess, zoho: writer.getDocument },
  { name: "read_document", title: "Read document", group: "docs", scope: DOCS_SCOPES.read, readOnly: true, description: "Read bounded document text. For a Google Doc it reads one tab, lists the tabs when there are several, and shows items that are not text as placeholders such as [image].", input: z.object({ ...documentInput, tab_id }), handler: google.readDocument, msScope: DOCS_SCOPES.microsoft, outlook: microsoft.readDocument, ...writerAccess, zoho: writer.readDocument },
  { name: "create_document", title: "Create document", group: "docs_edit", scope: DOCS_SCOPES.edit, msScope: DOCS_SCOPES.microsoftEdit, description: "Create a document with optional plain text.", input: z.object({ account, title: z.string().max(1024), text: z.string().max(100000).optional() }), handler: google.createDocument, outlook: microsoft.createDocument, ...writerAccess, zoho: writer.createDocument },
  { name: "append_document_text", title: "Append document text", group: "docs_edit", scope: DOCS_SCOPES.edit, description: "Append text to a document as a new paragraph.", input: z.object({ ...documentInput, tab_id, text: z.string().min(1).max(100000) }), handler: google.appendText, msScope: DOCS_SCOPES.microsoftEdit, outlook: microsoft.appendText },
  { name: "replace_document_text", destructive: true, title: "Replace document text", group: "docs_replace", scope: DOCS_SCOPES.edit, description: "Replace text after checking the revision and match count.", input: z.object({ ...documentInput, tab_id, match: z.string().min(1).max(1000).regex(/^[^\r\n]+$/), replacement: z.string().max(100000), revision: z.string().min(1).max(1024), expected_count: z.number().int().min(0).max(10000) }), handler: google.replaceText, msScope: DOCS_SCOPES.microsoftEdit, outlook: microsoft.replaceText },
  { name: "export_document", title: "Export document", group: "docs", scope: DOCS_SCOPES.export, msScope: DOCS_SCOPES.microsoft, readOnly: true, description: "Export a bounded PDF or text copy.", input: z.object({ ...documentInput, format: z.enum(["pdf", "text"]) }), handler: google.exportDocument, outlook: microsoft.exportDocument, ...writerAccess, zoho: writer.exportDocument },
];

export const docs: Area = {
  id: "docs", label: "Docs", description: "Read and edit documents",
  scopes: { google: [DOCS_SCOPES.read, DOCS_SCOPES.edit, DOCS_SCOPES.export], microsoft: [DOCS_SCOPES.microsoft], zoho: writer.scopes },
  services: {
    docs_create: { label: "Word changes", description: "Create Word files, append paragraphs and replace text in supported DOCX files. Microsoft grants write access to OneDrive files.", scopes: { google: [], microsoft: [DOCS_SCOPES.microsoftEdit], zoho: [] } },
  },
  groups: [
    { id: "docs", label: "Docs read", description: "Read and export documents", defaultOn: true },
    { id: "docs_edit", label: "Docs edit", description: "Create and append text", defaultOn: true },
    { id: "docs_replace", label: "Docs replace", description: "Replace text", defaultOn: false },
  ],
  tools: DOCS_TOOLS,
};
