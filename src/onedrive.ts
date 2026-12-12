// OneDrive (Microsoft Graph) versions of the files tools. `oneDrive` is passed to fileTools() in files-tools.ts as the Microsoft handlers.
// Only the account's own drive is reached (`/me/drive`); Files.Read and Files.ReadWrite do not cover files shared with the account.
// Ids are percent-encoded as one path segment (files-tools.ts also limits their characters). Names go into a path only for upload,
// where each is encoded as one segment. Search text is escaped for Graph's search(q='...') function and never used as a query language.
// Delete goes to the recycle bin; permanentDelete is never called. An upload asks Graph to rename on a name clash, so nothing is replaced.
import type { GraphClient } from "./graph";
import {
  type FileHandlers,
  type FileItem,
  type FileList,
  type FileSharing,
  checkFileSize,
  fileContent,
  uploadBytes,
} from "./files-tools";
import { MAX_ATTACHMENT_BYTES, ToolError } from "./tool-common";
import type { ToolCtx } from "./tools";

type Identity = { displayName?: string; email?: string };
type Facets = { user?: Identity; siteUser?: Identity; group?: Identity };
type DriveItem = {
  id: string;
  name?: string;
  size?: number;
  file?: { mimeType?: string };
  folder?: object;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  parentReference?: { id?: string };
  webUrl?: string;
  shared?: { owner?: Facets };
  // A shortcut to something in another drive. Its own id does not work under /me/drive.
  remoteItem?: DriveItem;
  createdBy?: Facets;
  deleted?: object;
};
type Permission = {
  roles?: string[];
  link?: { type?: string; scope?: string };
  grantedToV2?: Facets;
  grantedToIdentitiesV2?: Facets[];
};
type Page = { value?: DriveItem[]; "@odata.nextLink"?: string };

const enc = encodeURIComponent;
const FIELDS = "id,name,size,file,folder,createdDateTime,lastModifiedDateTime,parentReference,webUrl,shared,remoteItem,createdBy,deleted";

// The handlers here run only for Microsoft accounts, where hub.ts sets ctx.graph.
const graph = (ctx: ToolCtx): GraphClient => {
  if (!ctx.graph) throw new ToolError("This tool needs a Microsoft account");
  return ctx.graph;
};

const itemPath = (id: string) => `drive/items/${enc(id)}`;
const folderPath = (id?: string) => (id ? itemPath(id) : "drive/root");
// Graph's path addressing: the folder, then ":/name:" for a child by name.
const childByName = (parent: string | undefined, name: string) => `${folderPath(parent)}:/${enc(name)}:`;

const who = (i: Identity | undefined) => i?.email?.trim() || i?.displayName?.trim() || "";

function toItem(ctx: ToolCtx, raw: DriveItem): FileItem {
  const src = raw.remoteItem ?? raw;
  const isFolder = Boolean(src.folder);
  const owned = !raw.remoteItem;
  const sharedOwner = raw.shared?.owner;
  return {
    id: raw.id,
    name: raw.name ?? "",
    kind: isFolder ? "folder" : "file",
    mime_type: isFolder ? "" : (src.file?.mimeType ?? ""),
    size: isFolder ? null : (src.size ?? raw.size ?? null),
    created: raw.createdDateTime ?? "",
    modified: raw.lastModifiedDateTime ?? "",
    parent_id: raw.parentReference?.id ?? null,
    web_link: raw.webUrl ?? "",
    shared: Boolean(raw.shared),
    owned_by_me: owned,
    owner: owned ? ctx.email : who(sharedOwner?.user ?? sharedOwner?.siteUser) || who(raw.createdBy?.user),
  };
}

function toList(ctx: ToolCtx, page: Page, max: number): FileList {
  const files = (page.value ?? []).filter((i) => !i.deleted).slice(0, max).map((i) => toItem(ctx, i));
  return { account: ctx.alias, files, ...(page["@odata.nextLink"] ? { more: true as const } : {}) };
}

function roleOf(p: Permission): FileSharing["role"] {
  const roles = (p.roles ?? []).map((r) => r.toLowerCase());
  if (roles.some((r) => r.includes("owner"))) return "owner";
  if (p.link?.type === "edit" || roles.includes("write")) return "writer";
  return "reader";
}

function sharingOf(ctx: ToolCtx, p: Permission): FileSharing[] {
  const role = roleOf(p);
  const scope = p.link?.scope;
  if (scope === "anonymous") return [{ type: "anyone", role, who: "anyone" }];
  if (scope === "organization") return [{ type: "domain", role, who: ctx.email.split("@")[1] ?? "" }];
  if (scope === "existingAccess") return [];
  const people = p.grantedToIdentitiesV2?.length ? p.grantedToIdentitiesV2 : p.grantedToV2 ? [p.grantedToV2] : [];
  const out: FileSharing[] = [];
  for (const f of people) {
    if (f.group && who(f.group)) out.push({ type: "group", role, who: who(f.group) });
    else if (who(f.user ?? f.siteUser)) out.push({ type: "user", role, who: who(f.user ?? f.siteUser) });
  }
  return out;
}

async function metadata(g: GraphClient, id: string): Promise<DriveItem> {
  return g.request<DriveItem>("GET", itemPath(id), { query: { $select: FIELDS } });
}

// Graph's search(q='...') takes the text in a quoted OData string: double any single quote, then encode the rest as one path segment.
function searchPath(text: string): string {
  const q = text.replace(/[\x00-\x1f\x7f]+/g, " ").trim();
  if (!q) throw new ToolError("query is empty.");
  return `drive/root/search(q='${enc(q.replace(/'/g, "''")).replace(/[()]/g, (c) => (c === "(" ? "%28" : "%29"))}')`;
}

// Upload sessions return a pre-authorised address from Graph. The bytes go there without the account's token.
async function putToSession(uploadUrl: string, bytes: Uint8Array): Promise<DriveItem> {
  let url: URL;
  try {
    url = new URL(uploadUrl);
  } catch {
    throw new ToolError("OneDrive returned an upload address that is not a URL.");
  }
  if (url.protocol !== "https:") throw new ToolError("OneDrive returned an upload address that is not https.");
  const res = await fetch(url, { method: "PUT", headers: { "content-range": `bytes 0-${bytes.length - 1}/${bytes.length}` }, body: bytes });
  if (!res.ok) {
    await res.body?.cancel();
    throw new ToolError(`OneDrive refused the upload (${res.status}).`);
  }
  const item = (await res.json().catch(() => null)) as DriveItem | null;
  if (!item?.id) throw new ToolError("OneDrive did not confirm the upload.");
  return item;
}

// Graph answers /content with a redirect to a pre-authenticated download address on another host. It is fetched without the
// account's token, and read in chunks that stop once past the limit, since the item may report no size.
async function download(location: string): Promise<Uint8Array> {
  let url: URL;
  try {
    url = new URL(location);
  } catch {
    throw new ToolError("OneDrive did not give a download address.");
  }
  if (url.protocol !== "https:") throw new ToolError("OneDrive returned a download address that is not https.");
  const res = await fetch(url);
  if (!res.ok) {
    await res.body?.cancel();
    throw new ToolError(`OneDrive refused the download (${res.status}).`);
  }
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

export const oneDrive: FileHandlers = {
  async search_files(ctx, a) {
    const page = await graph(ctx).request<Page>("GET", searchPath(a.query), { query: { $top: a.max_results, $select: FIELDS } });
    return toList(ctx, page, a.max_results);
  },

  async list_folder(ctx, a) {
    const page = await graph(ctx).request<Page>("GET", `${folderPath(a.folder_id)}/children`, {
      query: { $top: a.max_results, $orderby: "name", $select: FIELDS },
    });
    return { ...toList(ctx, page, a.max_results), folder_id: a.folder_id ?? null };
  },

  async get_file(ctx, a) {
    const g = graph(ctx);
    const item = await metadata(g, a.file_id);
    const perms = await g.request<{ value?: Permission[] }>("GET", `${itemPath(a.file_id)}/permissions`);
    const sharing = (perms.value ?? []).flatMap((p) => sharingOf(ctx, p));
    return { account: ctx.alias, file: { ...toItem(ctx, item), sharing } };
  },

  async read_file(ctx, a) {
    const g = graph(ctx);
    const item = toItem(ctx, await metadata(g, a.file_id));
    if (item.kind === "folder") throw new ToolError("That is a folder, not a file. Use list_folder.");
    checkFileSize(item.size);
    const { location } = await g.request<{ location: string }>("GET", `${itemPath(a.file_id)}/content`, { location: true });
    const bytes = await download(location);
    if (a.as_text) {
      try {
        new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(bytes);
      } catch {
        throw new ToolError("This file is not UTF-8 text. Read it without as_text to get base64.");
      }
    }
    return fileContent(ctx, { id: a.file_id, name: item.name, mime_type: item.mime_type }, bytes, a.as_text);
  },

  async create_folder(ctx, a) {
    // Graph's default on a clash is to fail, so an existing folder of the same name is reported, not duplicated.
    const created = await graph(ctx).request<DriveItem>("POST", `${folderPath(a.parent_id)}/children`, { body: { name: a.name, folder: {} } });
    return { account: ctx.alias, file: toItem(ctx, created) };
  },

  // OneDrive names the type from the file extension, so a.mime_type is not sent.
  async upload_file(ctx, a) {
    const g = graph(ctx);
    const bytes = uploadBytes(a);
    const target = childByName(a.parent_id, a.name);
    let created: DriveItem;
    if (bytes.length === 0) {
      // An upload session cannot carry an empty range, but a simple upload with no body creates an empty file.
      created = await g.request<DriveItem>("PUT", `${target}/content`, { query: { "@microsoft.graph.conflictBehavior": "rename" } });
    } else {
      const session = await g.request<{ uploadUrl?: string }>("POST", `${target}/createUploadSession`, {
        body: { item: { "@microsoft.graph.conflictBehavior": "rename" } },
      });
      if (!session.uploadUrl) throw new ToolError("OneDrive did not start the upload.");
      created = await putToSession(session.uploadUrl, bytes);
    }
    return { account: ctx.alias, file: toItem(ctx, created) };
  },

  async rename_file(ctx, a) {
    const updated = await graph(ctx).request<DriveItem>("PATCH", itemPath(a.file_id), { body: { name: a.name } });
    return { account: ctx.alias, file: toItem(ctx, updated) };
  },

  async move_file(ctx, a) {
    const updated = await graph(ctx).request<DriveItem>("PATCH", itemPath(a.file_id), { body: { parentReference: { id: a.folder_id } } });
    return { account: ctx.alias, file: toItem(ctx, updated) };
  },

  // DELETE on a drive item moves it to the recycle bin, where it can be restored.
  async trash_file(ctx, a) {
    await graph(ctx).request("DELETE", itemPath(a.file_id));
    return { account: ctx.alias, file_id: a.file_id, trashed: true as const };
  },

  async share_file(ctx, a) {
    const res = await graph(ctx).request<{ value?: unknown[] }>("POST", `${itemPath(a.file_id)}/invite`, {
      body: {
        recipients: a.with.map((email) => ({ email })),
        roles: [a.role === "writer" ? "write" : "read"],
        requireSignIn: true,
        sendInvitation: a.notify,
      },
    });
    if (!Array.isArray(res.value) || res.value.length === 0) throw new ToolError("OneDrive did not confirm the share.");
    return { account: ctx.alias, file_id: a.file_id, shared_with: a.with, role: a.role, notified: a.notify };
  },
};
