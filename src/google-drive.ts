// Google Drive versions of the files tools (the Google half of src/files-tools.ts), exported as `googleDrive`.
// Ids are percent-encoded as one path segment. Search words go into a Drive query only as an escaped string literal.
// Trash only: files are changed with trashed=true, and files.delete is never called. Whether a tool may run is decided in hub.ts.

import type { AccessToken, Tokens } from "./gmail";
import { readCapped } from "./events";
import { type FileHandlers, type FileItem, type FileSharing, MAX_SHARING_ENTRIES, MAX_SHARING_IDENTITY_LENGTH, checkDestination, checkFileSize, fileContent, uploadBytes } from "./files-tools";
import { MAX_ATTACHMENT_BYTES, ToolError } from "./tool-common";
import type { ToolCtx } from "./tools";

const API = "https://www.googleapis.com";
const FOLDER = "application/vnd.google-apps.folder";
const GOOGLE_DOC = "application/vnd.google-apps.";
// Google's own documents cannot be downloaded, only exported. The first is the text export, used with as_text.
const EXPORT_TEXT: Record<string, string> = {
  [`${GOOGLE_DOC}document`]: "text/plain",
  [`${GOOGLE_DOC}spreadsheet`]: "text/csv",
  [`${GOOGLE_DOC}presentation`]: "text/plain",
};

const enc = encodeURIComponent;
const FILE_FIELDS = "id,name,mimeType,size,createdTime,modifiedTime,parents,webViewLink,shared,ownedByMe,owners(emailAddress,displayName),trashed,driveId";

interface DriveFile {
  id: string;
  name: string;
  mimeType: string;
  size?: string;
  createdTime?: string;
  modifiedTime?: string;
  parents?: string[];
  webViewLink?: string;
  shared?: boolean;
  ownedByMe?: boolean;
  owners?: { emailAddress?: string; displayName?: string }[];
  trashed?: boolean;
  // Set for items in a shared drive, where Drive reports no owner, shared state or permissions.
  driveId?: string;
  permissions?: { type?: string; role?: string; emailAddress?: string; domain?: string }[];
}
type Query = Record<string, string | number | boolean | undefined>;

// The tools get a GmailClient and no Drive client, so Drive calls borrow the account's token cache from it.
// This is the one place that reaches into the client; swap it for the shared Google request when that exists.
// Clients that have already made a Drive request. The hub makes one client per tool call, so this keys one tool call.
const driveUsed = new WeakSet<object>();

// As in GmailClient, only a client's first Drive request may retry a 401, so later calls cannot each add a refresh.
function authorisation(ctx: ToolCtx): { tokens: Tokens; retryOn401: boolean } {
  if (ctx.provider !== "google") throw new ToolError("This tool needs a Google account");
  const client = ctx.gmail as unknown as { tokens?: Tokens; retryOn401?: boolean };
  if (!client.tokens) throw new ToolError("This tool needs a Google account");
  const first = !driveUsed.has(client);
  driveUsed.add(client);
  return { tokens: client.tokens, retryOn401: client.retryOn401 !== false && first };
}

async function driveError(res: Response): Promise<ToolError> {
  const { text, over } = await readCapped(res.body, 8192);
  let message: unknown;
  if (!over) {
    try { message = JSON.parse(text)?.error?.message; } catch { /* Non-JSON error page. */ }
  }
  return new ToolError(`Google Drive error ${res.status}: ${typeof message === "string" ? message : "request failed"}`);
}

// One refresh and one repeat on a 401, on the client's first Drive request only. Budgeted fan-out turns the repeat off.
async function send(ctx: ToolCtx, method: string, path: string, opts: { query?: Query; headers?: Record<string, string>; body?: string | Uint8Array } = {}): Promise<Response> {
  const { tokens, retryOn401 } = authorisation(ctx);
  const url = new URL(`${ctx.gmail.googleApiBase(API)}${path}`);
  for (const [k, v] of Object.entries(opts.query ?? {})) if (v !== undefined) url.searchParams.set(k, String(v));
  // Without this Drive answers "not found" for anything in a shared drive. files.export has no such parameter.
  if (!path.endsWith("/export")) url.searchParams.set("supportsAllDrives", "true");
  let rejected: AccessToken | undefined;
  for (let attempt = 0; ; attempt++) {
    const access = await tokens.get(rejected);
    rejected = access;
    const res = await ctx.gmail.driveFetch(url, { method, headers: { authorization: `Bearer ${access.token}`, ...opts.headers }, body: opts.body });
    if (res.status === 401 && attempt === 0 && retryOn401) {
      await res.body?.cancel();
      continue;
    }
    if (!res.ok) throw await driveError(res);
    return res;
  }
}

async function json<T>(ctx: ToolCtx, method: string, path: string, opts: { query?: Query; body?: unknown } = {}): Promise<T> {
  const body = opts.body === undefined ? undefined : JSON.stringify(opts.body);
  const res = await send(ctx, method, path, { query: opts.query, body, headers: body === undefined ? undefined : { "content-type": "application/json" } });
  return (res.status === 204 ? {} : await res.json()) as T;
}

// Stops reading as soon as the limit is passed, so an exported document of unknown size cannot fill memory.
async function bytes(ctx: ToolCtx, path: string, query: Query): Promise<Uint8Array> {
  const res = await send(ctx, "GET", path, { query });
  const reader = res.body?.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  while (reader) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.length;
    if (total > MAX_ATTACHMENT_BYTES) {
      await reader.cancel();
      throw new ToolError(`File is over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
    }
    chunks.push(value);
  }
  const out = new Uint8Array(total);
  let at = 0;
  for (const c of chunks) {
    out.set(c, at);
    at += c.length;
  }
  return out;
}

// A string literal for a Drive query: backslash and quote escaped, control characters turned into spaces.
const literal = (s: string) => `'${s.replace(/[\x00-\x1f\x7f]/g, " ").replace(/\\/g, "\\\\").replace(/'/g, "\\'")}'`;

function item(f: DriveFile): FileItem {
  const folder = f.mimeType === FOLDER;
  const owner = f.owners?.[0];
  return {
    id: f.id,
    name: f.name,
    kind: folder ? "folder" : "file",
    mime_type: folder ? "" : f.mimeType,
    size: !folder && f.size !== undefined ? Number(f.size) : null,
    created: f.createdTime ?? "",
    modified: f.modifiedTime ?? "",
    parent_id: f.parents?.[0] ?? null,
    web_link: f.webViewLink ?? "",
    shared: f.driveId ? null : f.shared === true,
    owned_by_me: f.ownedByMe === true,
    owner: owner?.emailAddress ?? owner?.displayName ?? "",
    ...(f.trashed ? { trashed: true as const } : {}),
  };
}

function sharing(f: DriveFile): { sharing: FileSharing[]; sharing_truncated?: true; sharing_note?: string } {
  const out: FileSharing[] = [];
  // Drive leaves the list out, rather than sending an empty one, when the account may not see it.
  if (!f.permissions) return { sharing: out, sharing_truncated: true, sharing_note: "Google did not give the sharing list for this file, so others may have access. Check it in Drive." };
  const { permissions } = f;
  let truncated = permissions.length > MAX_SHARING_ENTRIES;
  for (const p of permissions.slice(0, MAX_SHARING_ENTRIES)) {
    if (p.type !== "user" && p.type !== "group" && p.type !== "domain" && p.type !== "anyone") continue;
    const role = p.role === "owner" ? "owner" : p.role === "reader" ? "reader" : p.role === "commenter" ? "commenter" : "writer";
    const who = p.type === "anyone" ? "anyone" : (p.emailAddress ?? p.domain ?? "");
    if (who.length > MAX_SHARING_IDENTITY_LENGTH) truncated = true;
    out.push({ type: p.type, role, who: who.slice(0, MAX_SHARING_IDENTITY_LENGTH) });
  }
  return { sharing: out, ...(truncated ? { sharing_truncated: true as const } : {}) };
}

async function listFiles(ctx: ToolCtx, q: string, max: number, extra: Query) {
  const res = await json<{ files?: DriveFile[]; nextPageToken?: string; incompleteSearch?: boolean }>(ctx, "GET", "/drive/v3/files", {
    query: { q, pageSize: max, ...extra, includeItemsFromAllDrives: true, fields: `nextPageToken,incompleteSearch,files(${FILE_FIELDS})` },
  });
  return {
    account: ctx.alias,
    files: (res.files ?? []).map(item),
    ...(res.nextPageToken || res.incompleteSearch ? { more: true as const } : {}),
    ...(res.incompleteSearch ? { note: "Google did not search every shared drive, so some files may be missing. Try again, or search for the file by name." } : {}),
  };
}

const fileUrl = (id: string) => `/drive/v3/files/${enc(id)}`;
const getFile = (ctx: ToolCtx, id: string, fields: string) => json<DriveFile>(ctx, "GET", fileUrl(id), { query: { fields } });

function multipart(metadata: unknown, mediaType: string, media: Uint8Array): { boundary: string; body: Uint8Array } {
  if (/[\r\n]/.test(mediaType)) throw new ToolError("Not a valid media type");
  const boundary = `postie-${crypto.randomUUID()}`;
  const te = new TextEncoder();
  const head = te.encode(`--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(metadata)}\r\n--${boundary}\r\nContent-Type: ${mediaType}\r\n\r\n`);
  const tail = te.encode(`\r\n--${boundary}--`);
  const body = new Uint8Array(head.length + media.length + tail.length);
  body.set(head, 0);
  body.set(media, head.length);
  body.set(tail, head.length + media.length);
  return { boundary, body };
}

export const googleDrive: FileHandlers = {
  // The default corpus holds only the shared drive files the account has already opened, so search and folder lists ask for all.
  search_files: (ctx, a) => listFiles(ctx, `fullText contains ${literal(a.query)} and trashed = false`, a.max_results, { corpora: "allDrives" }),

  async list_folder(ctx, a) {
    const list = await listFiles(ctx, `${literal(a.folder_id ?? "root")} in parents and trashed = false`, a.max_results, { orderBy: "folder,name", ...(a.folder_id ? { corpora: "allDrives" } : {}) });
    return { ...list, folder_id: a.folder_id ?? null };
  },

  async get_file(ctx, a) {
    const response = await send(ctx, "GET", fileUrl(a.file_id), { query: { fields: `${FILE_FIELDS},permissions(type,role,emailAddress,domain)` } });
    const data = await readCapped(response.body, MAX_ATTACHMENT_BYTES);
    if (data.over) throw new ToolError("Google Drive sharing information exceeds the byte limit.");
    const f = JSON.parse(data.text) as DriveFile;
    return { account: ctx.alias, file: { ...item(f), ...sharing(f) } };
  },

  async read_file(ctx, a) {
    const meta = await getFile(ctx, a.file_id, "id,name,mimeType,size");
    if (meta.mimeType === FOLDER) throw new ToolError("That is a folder. Use list_folder to see what is in it.");
    const file = { id: meta.id, name: meta.name, mime_type: meta.mimeType };
    if (meta.mimeType.startsWith(GOOGLE_DOC)) {
      const text = EXPORT_TEXT[meta.mimeType];
      if (!text) throw new ToolError("Postie can only read Google Docs, Sheets and Slides.");
      const target = a.as_text ? text : "application/pdf";
      const content = fileContent(ctx, file, await bytes(ctx, `${fileUrl(a.file_id)}/export`, { mimeType: target }), a.as_text, target);
      return target === "text/csv" ? { ...content, note: "Only the first sheet is included. Use get_workbook and read_range to read the others." } : content;
    }
    checkFileSize(meta.size === undefined ? null : Number(meta.size));
    return fileContent(ctx, file, await bytes(ctx, fileUrl(a.file_id), { alt: "media" }), a.as_text);
  },

  async destination(ctx, folderId) {
    const f = await getFile(ctx, folderId, "mimeType,trashed,shared,ownedByMe,driveId");
    checkDestination(f.mimeType === FOLDER, f.trashed === true);
    // Every member of a shared drive can see into it.
    return !!f.driveId || f.shared === true || f.ownedByMe !== true;
  },

  async create_folder(ctx, a) {
    const f = await json<DriveFile>(ctx, "POST", "/drive/v3/files", {
      query: { fields: FILE_FIELDS },
      body: { name: a.name, mimeType: FOLDER, ...(a.parent_id ? { parents: [a.parent_id] } : {}) },
    });
    return { account: ctx.alias, file: item(f) };
  },

  // Drive allows two files of one name in a folder, so this never replaces anything.
  async upload_file(ctx, a) {
    const { boundary, body } = multipart({ name: a.name, ...(a.parent_id ? { parents: [a.parent_id] } : {}) }, a.mime_type ?? "application/octet-stream", uploadBytes(a));
    const res = await send(ctx, "POST", "/upload/drive/v3/files", {
      query: { uploadType: "multipart", fields: FILE_FIELDS },
      headers: { "content-type": `multipart/related; boundary=${boundary}` },
      body,
    });
    return { account: ctx.alias, file: item((await res.json()) as DriveFile) };
  },

  async rename_file(ctx, a) {
    const f = await json<DriveFile>(ctx, "PATCH", fileUrl(a.file_id), { query: { fields: FILE_FIELDS }, body: { name: a.name } });
    return { account: ctx.alias, file: item(f) };
  },

  async move_file(ctx, a) {
    const now = await getFile(ctx, a.file_id, "id,parents");
    const remove = (now.parents ?? []).filter((p) => p !== a.folder_id);
    const f = await json<DriveFile>(ctx, "PATCH", fileUrl(a.file_id), {
      query: { addParents: a.folder_id, removeParents: remove.length ? remove.join(",") : undefined, fields: FILE_FIELDS },
      body: {},
    });
    return { account: ctx.alias, file: item(f) };
  },

  async trash_file(ctx, a) {
    await json(ctx, "PATCH", fileUrl(a.file_id), { query: { fields: "id" }, body: { trashed: true } });
    return { account: ctx.alias, file_id: a.file_id, trashed: true as const };
  },

  async share_file(ctx, a) {
    const people = a.with.filter((e, i) => a.with.findIndex((o) => o.toLowerCase() === e.toLowerCase()) === i);
    const done: string[] = [];
    for (const emailAddress of people) {
      try {
        await json(ctx, "POST", `${fileUrl(a.file_id)}/permissions`, {
          query: { sendNotificationEmail: a.notify, fields: "id" },
          body: { type: "user", role: a.role, emailAddress },
        });
      } catch (e) {
        if (!(e instanceof ToolError) || done.length === 0) throw e;
        throw new ToolError(`Shared with ${done.join(", ")} but not with ${emailAddress}: ${e.message}`);
      }
      done.push(emailAddress);
    }
    return { account: ctx.alias, file_id: a.file_id, shared_with: done, role: a.role, notified: a.notify };
  },
};
