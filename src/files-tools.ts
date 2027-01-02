// The files tools: one row per tool, the same arguments and result shapes for every provider.
// Each provider supplies a FileHandlers object: Google Drive in google-drive.ts (exported as `googleDrive`) and OneDrive in onedrive.ts
// (exported as `oneDrive`). The files area registers these handlers.
// Gating stays in hub.ts: each row names its group, its Google scope (`scope`) and its Microsoft scope (`msScope`).
// Rules for every handler:
// - Ids are percent-encoded as one path segment. Names and queries are never put into a URL path or query language unescaped.
// - File text goes through untrusted() (use fileContent below); names, sizes and dates do not.
// - Trash only. Never call a permanent delete.
// - Times are ISO 8601 with an offset ("Z" for UTC).

import { z } from "zod";
import { fromB64, toB64 } from "./crypto";
import { MAX_ATTACHMENT_BYTES, ToolError, account, stringList, untrusted } from "./tool-common";
import type { ToolCtx, ToolDef } from "./tools";

/** Read tools need `read`; a granted `write` scope covers it too (matched in providers.ts and microsoft.ts). */
export const FILE_SCOPES = {
  google: { read: "https://www.googleapis.com/auth/drive.readonly", write: "https://www.googleapis.com/auth/drive" },
  microsoft: { read: "Files.Read", write: "Files.ReadWrite" },
  zoho: { read: "WorkDrive.files.READ", users: "WorkDrive.users.READ", team: "WorkDrive.team.READ", download: "ZohoFiles.files.READ", create: "WorkDrive.files.CREATE", update: "WorkDrive.files.UPDATE", search: "ZohoSearch.securesearch.READ", sharing: "WorkDrive.files.sharing.CREATE" },
} as const;

export const MAX_SHARING_ENTRIES = 100;
export const MAX_SHARING_IDENTITY_LENGTH = 320;

// Google ids are [A-Za-z0-9_-]; OneDrive ids are upper-case letters and digits, or hex!digits on personal accounts.
// Dots are refused so "." and ".." cannot change which endpoint is called.
const fileId = (what: string) => z.string().regex(/^[A-Za-z0-9_!-]{1,256}$/, `Not a valid ${what}`).describe(what);
// OneDrive puts the name into the request path on upload, so separators and control characters are refused for every provider.
const fileName = z
  .string()
  .regex(/^(?!\.{1,2}$)[^/\\\x00-\x1f\x7f]{1,255}$/, "Not a valid name: no / or \\, no control characters, not . or ..")
  .describe("File or folder name, without a path");
const folderOrTop = (what: string) => fileId("Folder id").optional().describe(what);

export const FILE_INPUTS = {
  search_files: z.object({
    account,
    query: z.string().min(1).max(500).describe("Words to find in file names and contents. Plain words, not a provider query language."),
    max_results: z.number().int().min(1).max(50).default(20),
  }),
  list_folder: z.object({
    account,
    folder_id: folderOrTop('Folder to list. Leave it out for the top folder of the drive; leave it out with account "all".'),
    max_results: z.number().int().min(1).max(100).default(50),
  }),
  get_file: z.object({ account, file_id: fileId("File or folder id") }),
  read_file: z.object({
    account,
    file_id: fileId("File id"),
    as_text: z.boolean().default(false).describe("Read the file as UTF-8 text; otherwise base64 is returned"),
  }),
  create_folder: z.object({
    account,
    name: fileName,
    parent_id: folderOrTop("Folder to create it in. Leave it out for the top folder of the drive."),
  }),
  upload_file: z.object({
    account,
    name: fileName,
    parent_id: folderOrTop("Folder to put it in. Leave it out for the top folder of the drive."),
    content: z.string().max(1_400_000).describe(`File content, at most ${MAX_ATTACHMENT_BYTES} bytes once decoded`),
    encoding: z.enum(["text", "base64"]).default("text").describe("text: content is stored as UTF-8. base64: content is decoded first."),
    mime_type: z.string().regex(/^[A-Za-z0-9!#$&^_.+-]{1,127}\/[A-Za-z0-9!#$&^_.+-]{1,127}$/, "Not a valid media type").optional().describe("Media type, for example text/csv. Guessed by the provider when left out."),
  }),
  rename_file: z.object({ account, file_id: fileId("File or folder id"), name: fileName }),
  move_file: z.object({ account, file_id: fileId("File or folder id"), folder_id: fileId("Folder to move it into") }),
  trash_file: z.object({ account, file_id: fileId("File or folder id") }),
  share_file: z.object({
    account,
    file_id: fileId("File or folder id"),
    with: stringList(z.preprocess((value, ctx) => {
      if (Array.isArray(value) && value.length > 20) {
        ctx.addIssue({ code: "custom", message: "Give at most 20 email addresses" });
        return z.NEVER;
      }
      return value;
    }, z.array(z.email()).min(1).max(20))).describe("Email addresses to share with"),
    role: z.enum(["reader", "writer"]).default("reader").describe("reader can view; writer can edit"),
    notify: z.boolean().default(false).describe("Have the provider email each person a sharing notice"),
  }),
};

export type FileToolName = keyof typeof FILE_INPUTS;
export type FileArgs = { [K in FileToolName]: z.infer<(typeof FILE_INPUTS)[K]> };

/** One file or folder, the same for every provider. */
export interface FileItem {
  id: string;
  name: string;
  kind: "file" | "folder";
  // The provider's media type; "" for folders. Google's own documents keep theirs (application/vnd.google-apps.*).
  mime_type: string;
  // Bytes. Null for folders and for documents with no stored size (Google's own documents).
  size: number | null;
  created: string;
  modified: string;
  // Null when the provider gives none, for example a file shared with the account from someone else's drive.
  parent_id: string | null;
  // Opens the file in the provider's web view.
  web_link: string;
  shared: boolean | null;
  owned_by_me: boolean | null;
  // The owner's address, or their name when the provider gives no address; "" when unknown.
  owner: string;
  trashed?: true;
}

/** One grant of access. `who` is an address, a domain, or "anyone" for a link anyone can open. */
export interface FileSharing {
  type: "user" | "group" | "domain" | "anyone";
  role: "owner" | "writer" | "commenter" | "reader";
  who: string;
}

export interface FileList {
  account: string;
  files: FileItem[];
  // Set when the provider has more than max_results, or did not search everything.
  more?: true;
  note?: string;
}

export type ReadFileResult = {
  account: string;
  file_id: string;
  name: string;
  mime_type: string;
  size: number;
  // Set when a provider's own document was converted, to the media type it was converted to.
  exported_as?: string;
  note?: string;
} & ({ text: string } | { encoding: "base64"; data: string });

export interface FileResults {
  search_files: FileList;
  list_folder: FileList & { folder_id: string | null };
  get_file: { account: string; file: FileItem & { sharing: FileSharing[]; sharing_truncated?: true; sharing_note?: string } };
  read_file: ReadFileResult;
  create_folder: { account: string; file: FileItem };
  upload_file: { account: string; file: FileItem };
  rename_file: { account: string; file: FileItem };
  move_file: { account: string; file: FileItem };
  trash_file: { account: string; file_id: string; trashed: true };
  share_file: { account: string; file_id: string; shared_with: string[] | null; role: "reader" | "writer"; notified: boolean | null; note?: string };
}

/** Reads a folder that something is about to go into. Refuses an unusable one, and reports whether other people can see into it. */
export type Destination = (ctx: ToolCtx, folderId: string) => Promise<boolean>;

/** What a provider implements: one handler per files tool, and the destination check. */
export type FileHandlers = { [K in FileToolName]: (ctx: ToolCtx, args: FileArgs[K]) => Promise<FileResults[K]> } & { destination: Destination };

export class WrongDestination extends ToolError {}

export function checkDestination(folder: boolean, trashed: boolean): void {
  if (trashed) throw new WrongDestination("That folder is in the trash. Choose another folder, or restore it first.");
  if (!folder) throw new WrongDestination("The destination is not a folder.");
}

/** Refuses a file whose stored size is over the limit. Call it before fetching any bytes. */
export function checkFileSize(size: number | null | undefined): void {
  if (size != null && size > MAX_ATTACHMENT_BYTES) throw new ToolError(`File is ${size} bytes, over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
}

/** The read_file result for fetched bytes. Checks the limit again, since exported documents have no stored size. */
export function fileContent(ctx: ToolCtx, file: { id: string; name: string; mime_type: string }, bytes: Uint8Array, asText: boolean, exportedAs?: string): ReadFileResult {
  if (bytes.length > MAX_ATTACHMENT_BYTES) throw new ToolError(`File is over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
  const head = { account: ctx.alias, file_id: file.id, name: file.name, mime_type: file.mime_type, size: bytes.length, ...(exportedAs ? { exported_as: exportedAs } : {}) };
  if (!asText) return { ...head, encoding: "base64", data: toB64(bytes) };
  let text: string;
  try {
    text = new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(bytes);
  } catch {
    throw new ToolError("This file is not UTF-8 text. Read it without as_text to get base64.");
  }
  return { ...head, text: untrusted(ctx.alias, file.id, text) };
}

/** The bytes to upload, decoded and checked against the limit. */
export function uploadBytes(a: FileArgs["upload_file"]): Uint8Array {
  let bytes: Uint8Array;
  try {
    bytes = a.encoding === "base64" ? fromB64(a.content) : new TextEncoder().encode(a.content);
  } catch {
    throw new ToolError("content is not valid base64.");
  }
  if (bytes.length > MAX_ATTACHMENT_BYTES) throw new ToolError(`content is over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
  return bytes;
}

type RowMeta = Pick<ToolDef, "title" | "group" | "scope" | "msScope" | "description" | "allowAll" | "readOnly" | "destructive">;

const READ = { scope: FILE_SCOPES.google.read, msScope: FILE_SCOPES.microsoft.read };
const WRITE = { scope: FILE_SCOPES.google.write, msScope: FILE_SCOPES.microsoft.write };

const ROWS: { [K in FileToolName]: RowMeta } = {
  search_files: {
    title: "Search files",
    group: "files",
    ...READ,
    allowAll: true,
    readOnly: true,
    description: 'Search file names and contents. `account` may be "all" to search every enabled account (up to 10). WorkDrive searches discovered teams, and more indicates results may be incomplete. Trashed files are left out.',
  },
  list_folder: {
    title: "List folder",
    group: "files",
    ...READ,
    allowAll: true,
    readOnly: true,
    description: 'List a folder, or omit folder_id for the root. Use account "all" for up to 10 roots. WorkDrive needs a folder_id for accounts with multiple teams.',
  },
  get_file: {
    title: "Get file details",
    group: "files",
    ...READ,
    readOnly: true,
    description: "Get file or folder details and known shares. WorkDrive reports direct user access only. Check sharing_truncated before relying on the list. WorkDrive does not give the owner of most files; owned_by_me is then null, which means not known.",
  },
  read_file: {
    title: "Read file",
    group: "files",
    ...READ,
    readOnly: true,
    description: `Read a file's content (limit ${MAX_ATTACHMENT_BYTES} bytes). Set as_text to read it as text, which comes inside UNTRUSTED_EMAIL_CONTENT blocks; otherwise base64 is returned. Google Docs, Sheets and Slides are exported: as text (Sheets as CSV, first sheet only) with as_text, otherwise as PDF.`,
  },
  create_folder: {
    title: "Create folder",
    group: "files_edit",
    ...WRITE,
    description: "Create a folder. A parent_id folder that is shared with other people or owned by someone else needs the Share switch. On WorkDrive, so does any folder outside the account's own My Folders; access that comes from a parent folder may not be seen.",
  },
  // OneDrive's simple upload replaces a file of the same name unless told otherwise: ask it to rename instead.
  upload_file: {
    title: "Upload file",
    group: "files_edit",
    ...WRITE,
    description: `Create a new file from text or base64 content (limit ${MAX_ATTACHMENT_BYTES} bytes). It never replaces an existing file: a name already in the folder gets a second file alongside it. A parent_id folder that is shared with other people or owned by someone else needs the Share switch. On WorkDrive, so does any folder outside the account's own My Folders; access that comes from a parent folder may not be seen.`,
  },
  rename_file: {
    title: "Rename file",
    group: "files_edit",
    ...WRITE,
    description: "Rename a file or folder.",
  },
  move_file: {
    title: "Move file",
    group: "files_edit",
    ...WRITE,
    description: "Move a file or folder into another folder of the same account. A folder that is shared with other people or owned by someone else needs the Share switch. On WorkDrive, so does any folder outside the account's own My Folders; access that comes from a parent folder may not be seen.",
  },
  // Google: set trashed=true, never files.delete. OneDrive: DELETE on the item sends it to the recycle bin; never permanentDelete.
  trash_file: {
    title: "Trash file",
    group: "files_edit",
    ...WRITE,
    destructive: true,
    description: "Move a file or folder to the trash, where the owner can restore it. Nothing is deleted for good.",
  },
  share_file: {
    title: "Share file",
    group: "share",
    ...WRITE,
    destructive: true,
    description: "Share a file or folder with people by email address, to view or to edit. WorkDrive documents individual team members; external access depends on organisation settings. Off by default; the owner enables it per account.",
  },
};

// The argument naming the folder that each of these tools puts something into.
const DESTINATION: Partial<Record<FileToolName, "folder_id" | "parent_id">> = { move_file: "folder_id", upload_file: "parent_id", create_folder: "parent_id" };

/** The files tool rows, each calling the given provider's handler. */
type ZohoFileName = "search_files" | "list_folder" | "get_file" | "read_file" | "create_folder" | "upload_file" | "rename_file" | "move_file" | "trash_file" | "share_file";
export function fileTools(h: { google: FileHandlers; microsoft: FileHandlers; zoho?: Pick<FileHandlers, ZohoFileName | "destination"> }): ToolDef[] {
  return (Object.keys(ROWS) as FileToolName[]).map((name) => ({
    name,
    ...ROWS[name],
    input: FILE_INPUTS[name] as unknown as ToolDef["input"],
    handler: (ctx: ToolCtx, a: any) => h.google[name](ctx, a),
    outlook: (ctx: ToolCtx, a: any) => h.microsoft[name](ctx, a),
    ...(DESTINATION[name] ? { intoShared: async (ctx: ToolCtx, a: any) => {
      const folder: string | undefined = a[DESTINATION[name]!];
      // "root" is the account's own top folder, as is leaving parent_id out.
      return !!folder && folder !== "root" && h[ctx.provider]!.destination(ctx, folder);
    } } : {}),
    ...(h.zoho ? {
      zoho: (ctx: ToolCtx, a: any) => h.zoho![name](ctx, a),
      zohoScope: name === "create_folder" || name === "upload_file" ? FILE_SCOPES.zoho.create : name === "rename_file" || name === "move_file" || name === "trash_file" ? FILE_SCOPES.zoho.update : name === "search_files" ? FILE_SCOPES.zoho.search : name === "share_file" ? FILE_SCOPES.zoho.sharing : FILE_SCOPES.zoho.read,
      ...(name === "list_folder" ? { requiredScopes: (provider: string, args: { folder_id?: string }) => provider === "zoho" && !args?.folder_id ? [FILE_SCOPES.zoho.users, FILE_SCOPES.zoho.team] : [] } : {}),
      ...(name === "read_file" ? { requiredScopes: (provider: string) => provider === "zoho" ? [FILE_SCOPES.zoho.download] : [] } : {}),
      ...(name === "move_file" ? { requiredScopes: (provider: string) => provider === "zoho" ? [FILE_SCOPES.zoho.read] : [] } : {}),
      ...(name === "create_folder" || name === "upload_file" ? { requiredScopes: (provider: string, args: { parent_id?: string }) => provider === "zoho" ? [FILE_SCOPES.zoho.read, ...(!args?.parent_id ? [FILE_SCOPES.zoho.users, FILE_SCOPES.zoho.team] : [])] : [] } : {}),
      ...(name === "search_files" ? { requiredScopes: (provider: string) => provider === "zoho" ? [FILE_SCOPES.zoho.users, FILE_SCOPES.zoho.team] : [] } : {}),
      ...(name === "share_file" ? { requiredScopes: (provider: string) => provider === "zoho" ? [FILE_SCOPES.zoho.read] : [] } : {}),
    } : {}),
  }));
}
