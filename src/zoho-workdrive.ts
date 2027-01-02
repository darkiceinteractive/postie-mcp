import type { FileArgs, FileHandlers, FileItem, FileSharing } from "./files-tools";
import { checkDestination, checkFileSize, fileContent, uploadBytes } from "./files-tools";
import type { ToolCtx } from "./tools";
import { MAX_ATTACHMENT_BYTES, ToolError } from "./tool-common";
import { ZohoError, type ZohoBinary } from "./zoho-client";

// Team, current user, private space and its first page.
export const WORKDRIVE_ROOT_READS = 4;

type ObjectValue = Record<string, unknown>;
type Resource = { id: string; type: string; attributes?: ObjectValue };
const object = (v: unknown): v is ObjectValue => !!v && typeof v === "object" && !Array.isArray(v);
const id = (value: unknown): string => {
  if (typeof value !== "string" || !/^[A-Za-z0-9_!-]{1,256}$/.test(value)) throw new ToolError("Zoho WorkDrive returned an invalid identifier");
  return value;
};
const segment = (value: unknown) => encodeURIComponent(id(value));
const timestamp = (value: unknown): string => {
  if (typeof value !== "number" || !Number.isFinite(value)) return "";
  const d = new Date(value);
  return Number.isFinite(d.valueOf()) ? d.toISOString() : "";
};
const resources = (value: unknown, type: string): Resource[] => {
  if (!Array.isArray(value) || value.length > 5000) throw new ToolError("Zoho WorkDrive returned an invalid response");
  return value.map((x) => {
    if (!object(x) || x.type !== type || !object(x.attributes)) throw new ToolError("Zoho WorkDrive returned an invalid resource");
    return { id: id(x.id), type, attributes: x.attributes };
  });
};
const one = (value: unknown, type: string): Resource => {
  const items = resources(Array.isArray(value) ? value : [value], type);
  if (items.length !== 1) throw new ToolError("Zoho WorkDrive did not identify one resource");
  return items[0];
};
const no = (value: unknown) => value === undefined || value === null || /^(false|0)?$/i.test(String(value));
const moreLink = (body: ObjectValue) => object(body.links) && (Boolean(body.links.next) || (object(body.links.cursor) && !no(body.links.cursor.has_next)));

function sequence(ctx: ToolCtx, minimum: number) {
  if (!ctx.zoho) throw new ToolError("Zoho WorkDrive is not available for this account");
  let remaining = Math.max(0, Math.min(50, ctx.callBudget ?? 50));
  if (remaining < minimum) throw new ToolError("Not enough requests available to read Zoho WorkDrive");
  const zoho = ctx.zoho;
  return {
    get remaining() { return remaining; },
    async get(path: string, query?: Record<string, string | number>): Promise<ObjectValue> {
      if (!remaining) throw new ToolError("Not enough requests available to finish reading Zoho WorkDrive");
      remaining--;
      try {
        const body = await zoho.request<ObjectValue>("workdrive", "GET", path, { query, retryOnThrottle: false });
        if (!object(body) || "errors" in body || "error" in body) throw new ToolError("Zoho WorkDrive returned an invalid response");
        return body;
      } catch (e) {
        if (e instanceof ZohoError) throw new ToolError(`Zoho WorkDrive could not read that resource (status ${e.status})`, { cause: e });
        throw e;
      }
    },
  };
}

// WorkDrive says My Folders, a private space, is not a folder.
const isFolder = (a: ObjectValue) => a.type === "folder" || a.type === "privatespace" || a.is_folder === true;

// `space` is the account's private space, when the caller has looked it up. Only being in it shows that a file is the account's own:
// the `owner` WorkDrive gives is not a user, and the creator of a file in someone else's folder does not own it.
function item(r: Resource, ctx: ToolCtx, space?: string): FileItem {
  const a = r.attributes!;
  const kind = isFolder(a) ? "folder" : a.type === "file" || a.is_folder === false ? "file" : null;
  if (!kind || typeof a.name !== "string") throw new ToolError("Zoho WorkDrive returned invalid file details");
  const storage = object(a.storage_info) ? a.storage_info : {};
  const size = typeof storage.size_in_bytes === "number" && Number.isSafeInteger(storage.size_in_bytes) && storage.size_in_bytes >= 0 ? storage.size_in_bytes : null;
  const owned = space !== undefined && a.library_id === space;
  return {
    id: r.id, name: a.name, kind, mime_type: typeof a.mime_type === "string" ? a.mime_type : "",
    size: kind === "folder" ? null : size,
    created: timestamp(a.created_time_in_millisecond), modified: timestamp(a.modified_time_in_millisecond),
    parent_id: typeof a.parent_id === "string" && a.parent_id ? id(a.parent_id) : null,
    web_link: typeof a.permalink === "string" && /^https:\/\//i.test(a.permalink) ? a.permalink : "",
    shared: null, owned_by_me: owned || null, owner: owned ? ctx.email : "",
  };
}

// Direct shares ("permissions") or external share links ("links") that have not expired.
const unexpired = (body: ObjectValue, type: "permissions" | "links"): Resource[] => resources(body.data, type).filter(p => {
  const expired = p.attributes!.is_expired;
  return expired !== true && expired !== "true";
});

// The account's own entry in a list of permissions. Everything in it that says who it is for must be the user, and an address alone
// does so only on a personal entry. My Folders lists its user by share_to, with no address.
function isOwn({ attributes }: Resource, ctx: ToolCtx): boolean {
  const { share_to, email_id, share_to_entity_info: info, shared_type } = attributes!;
  const given = (value: unknown) => value !== undefined && value !== null && value !== "";
  const emails = [email_id, object(info) ? info.email_id : undefined].filter(given);
  const identified = given(share_to) ? String(share_to) === ctx.zoho?.zuid : emails.length > 0 && (shared_type === undefined || shared_type === "personal");
  return identified && emails.every(email => String(email).toLowerCase() === ctx.email?.toLowerCase());
}

async function root(seq: ReturnType<typeof sequence>, zuid: string | undefined): Promise<string> {
  if (!zuid || !/^\d+$/.test(zuid)) throw new ToolError("Zoho WorkDrive could not identify the account. Give a folder_id.");
  const teams = await seq.get(`/users/${zuid}/teams`);
  if (moreLink(teams)) throw new ToolError("Zoho WorkDrive has more than one page of teams. Give a folder_id.");
  const teamList = resources(Array.isArray(teams.data) ? teams.data : [teams.data], "teams");
  if (teamList.length === 0) throw new ToolError("This Zoho account has no WorkDrive team.");
  if (teamList.length > 1) throw new ToolError("This account has multiple WorkDrive teams. Give a folder_id for the team to browse.");
  const member = one((await seq.get(`/teams/${segment(teamList[0].id)}/currentuser`)).data, "users");
  const space = one((await seq.get(`/users/${segment(member.id)}/privatespace`)).data, "privatespace");
  return space.id;
}

// Any other failed read says nothing about the folder, so it is passed on.
const denied = (e: unknown) => e instanceof ToolError && e.cause instanceof ZohoError && [403, 404].includes(e.cause.status);

// Whether a folder is the account's private space (My Folders) or in it. A library the account is refused is not its own.
async function inOwnSpace(seq: ReturnType<typeof sequence>, folder: ObjectValue, zuid: string | undefined): Promise<boolean> {
  let library = folder;
  if (folder.type !== "privatespace") {
    if (!folder.library_id) return false;
    let data: unknown;
    try {
      data = (await seq.get(`/files/${segment(folder.library_id)}`)).data;
    } catch (e) {
      if (denied(e)) return false;
      throw e;
    }
    if (object(data) && data.type !== "files") return false;
    const found = one(data, "files");
    if (found.id !== folder.library_id) return false;
    library = found.attributes!;
  }
  return library.type === "privatespace" && !!zuid && String(library.creator) === zuid;
}

async function change(ctx: ToolCtx, method: "POST" | "PATCH", path: string, attributes: ObjectValue): Promise<Resource> {
  if (!ctx.zoho) throw new ToolError("Zoho WorkDrive is not available for this account");
  const response = await ctx.zoho.request<ObjectValue>("workdrive", method, path, { body: { data: { attributes, type: "files" } }, once: true });
  if (!object(response) || "errors" in response || "error" in response) throw new ToolError("Zoho WorkDrive did not confirm the change. Check the file before trying again.");
  return one(response.data, "files");
}

export const zohoWorkdrive: FileHandlers = {
  async search_files(ctx, args) {
    const seq = sequence(ctx, 2);
    const zuid = ctx.zoho?.zuid;
    if (!zuid || !/^\d+$/.test(zuid)) throw new ToolError("Zoho WorkDrive could not identify the account.");
    const teams = await seq.get(`/users/${zuid}/teams`);
    if (moreLink(teams)) throw new ToolError("Zoho WorkDrive returned more than one page of teams; search cannot cover them safely.");
    const list = resources(Array.isArray(teams.data) ? teams.data : [teams.data], "teams");
    const files: FileItem[] = [];
    let more = false;
    for (const team of list) {
      if (!seq.remaining || files.length >= args.max_results) { more = true; break; }
      const response = await seq.get(`/teams/${segment(team.id)}/records`, { "search[all]": args.query, "page[limit]": 50, "page[offset]": 0 });
      const data = resources(response.data, "files");
      if (data.length > 50) throw new ToolError("Zoho WorkDrive returned too many search results.");
      files.push(...data.filter(r => Number(r.attributes?.status) !== 51).map(r => item(r, ctx)));
      if (moreLink(response) || data.length === 50) more = true;
    }
    return { account: ctx.alias, files: files.slice(0, args.max_results), ...(more || files.length > args.max_results ? { more: true as const } : {}) };
  },
  async list_folder(ctx: ToolCtx, args: FileArgs["list_folder"]) {
    if (args.folder_id !== undefined) id(args.folder_id);
    const seq = sequence(ctx, args.folder_id ? 1 : WORKDRIVE_ROOT_READS);
    const folder = args.folder_id ?? await root(seq, ctx.zoho?.zuid);
    const path = args.folder_id ? `/files/${segment(folder)}/files` : `/privatespace/${segment(folder)}/files`;
    const files: FileItem[] = [];
    let offset = 0;
    let more = false;
    while (seq.remaining > 0) {
      const page = await seq.get(path, { "page[offset]": offset, "page[limit]": 50 });
      const data = resources(page.data, "files");
      if (data.length > 50) throw new ToolError("Zoho WorkDrive returned too many files");
      files.push(...data.map((r) => item(r, ctx, args.folder_id ? undefined : folder)));
      more = moreLink(page) || data.length === 50;
      if (files.length > args.max_results || !more) break;
      offset += data.length;
      if (!data.length) throw new ToolError("Zoho WorkDrive returned an invalid page");
    }
    return { account: ctx.alias, folder_id: args.folder_id ?? null, files: files.slice(0, args.max_results), ...(more || files.length > args.max_results ? { more: true as const } : {}) };
  },
  async get_file(ctx: ToolCtx, args: FileArgs["get_file"]) {
    const fileId = segment(args.file_id);
    const seq = sequence(ctx, 2);
    const file = item(one((await seq.get(`/files/${fileId}`)).data, "files"), ctx);
    if (file.id !== args.file_id) throw new ToolError("Zoho WorkDrive returned a different file");
    const permissions = unexpired(await seq.get(`/files/${fileId}/permissions`), "permissions");
    const sharing: FileSharing[] = [];
    for (const p of permissions.slice(0, 100)) {
      const a = p.attributes!;
      if (a.shared_type !== "personal" || typeof a.email_id !== "string" || !a.email_id || a.email_id.length > 320) continue;
      const role = Number(a.role_id);
      const mapped = role === 5 ? "writer" : role === 34 || (role === 6 && file.kind === "folder") ? "reader" : role === 6 && file.kind === "file" ? "commenter" : null;
      if (mapped) sharing.push({ type: "user", who: a.email_id, role: mapped });
    }
    return { account: ctx.alias, file: { ...file, shared: permissions.some(p => !isOwn(p, ctx)) ? true : null, sharing, sharing_truncated: true as const, sharing_note: "Direct user shares shown where their roles are recognised. Team, inherited and external-link access may also exist." } };
  },
  async read_file(ctx: ToolCtx, args: FileArgs["read_file"]) {
    const fileId = segment(args.file_id);
    const seq = sequence(ctx, 2);
    const file = item(one((await seq.get(`/files/${fileId}`)).data, "files"), ctx);
    if (file.id !== args.file_id || file.kind !== "file") throw new ToolError("Zoho WorkDrive did not return the requested file.");
    checkFileSize(file.size);
    const content = await ctx.zoho!.request<ZohoBinary>("workdrive-download", "GET", `/${fileId}`, { binary: true, maxBytes: MAX_ATTACHMENT_BYTES, retryOnThrottle: false });
    if (!content || !(content.bytes instanceof ArrayBuffer)) throw new ToolError("Zoho WorkDrive returned invalid file content.");
    return fileContent(ctx, file, new Uint8Array(content.bytes), args.as_text);
  },
  async destination(ctx, folderId) {
    const folder = segment(folderId);
    const seq = sequence(ctx, 4);
    let data: unknown;
    try {
      data = (await seq.get(`/files/${folder}`)).data;
    } catch (e) {
      if (!denied(e)) throw e;
      // A folder that can be listed but not described may be a Team Folder, which has members.
      await seq.get(`/files/${folder}/files`, { "page[limit]": 1 }).catch(() => { throw e; });
      return true;
    }
    if (object(data) && data.id === folderId && data.type === "teamfolders") return true;
    const found = one(data, "files");
    if (found.id !== folderId) throw new ToolError("Zoho WorkDrive returned a different folder.");
    const a = found.attributes!;
    // 51 is trashed and 61 deleted. is_folder false does not make a file: a Team Folder may say so too. Only a file has an extension.
    checkDestination(isFolder(a) || !(a.type === "file" || (a.is_folder === false && a.extn)), [51, 61].includes(Number(a.status)));
    if (!no(a.is_published)) return true;
    if (!await inOwnSpace(seq, a, ctx.zoho?.zuid)) return true;
    const permissions = await seq.get(`/files/${folder}/permissions`);
    if (moreLink(permissions) || unexpired(permissions, "permissions").some(p => !isOwn(p, ctx))) return true;
    const links = await seq.get(`/files/${folder}/links`);
    return moreLink(links) || unexpired(links, "links").length > 0;
  },
  async create_folder(ctx, args) {
    if (args.name.length > 200) throw new ToolError("Zoho WorkDrive folder names cannot exceed 200 characters.");
    const seq = sequence(ctx, args.parent_id ? 1 : 4);
    const space = args.parent_id ? undefined : await root(seq, ctx.zoho?.zuid);
    const parent = space ?? id(args.parent_id);
    const resource = await change(ctx, "POST", "/files", { parent_id: parent, name: args.name });
    const file = item(resource, ctx, space);
    if (file.kind !== "folder") throw new ToolError("Zoho WorkDrive did not confirm folder creation. Check the folder before trying again.");
    return { account: ctx.alias, file };
  },
  async upload_file(ctx, args) {
    const bytes = uploadBytes(args);
    const seq = sequence(ctx, args.parent_id ? 2 : 5);
    const space = args.parent_id ? undefined : await root(seq, ctx.zoho?.zuid);
    const parent = space ?? id(args.parent_id);
    const multipart = new FormData();
    multipart.set("parent_id", parent);
    multipart.set("filename", encodeURIComponent(args.name));
    multipart.set("override-name-exist", "false");
    multipart.set("content", new Blob([new Uint8Array(bytes)], { type: args.mime_type ?? "application/octet-stream" }), args.name);
    const response = await ctx.zoho!.request<ObjectValue>("workdrive", "POST", "/upload", { multipart, once: true });
    if (!object(response) || !Array.isArray(response.data) || response.data.length !== 1 || !object(response.data[0]) || !object(response.data[0].attributes)) throw new ToolError("Zoho did not confirm the upload. Check the folder before trying again.");
    const uploadedId = id(response.data[0].attributes.resource_id);
    const file = item(one((await seq.get(`/files/${segment(uploadedId)}`)).data, "files"), ctx, space);
    if (file.id !== uploadedId || file.kind !== "file") throw new ToolError("Zoho did not confirm the uploaded file. Check the folder before trying again.");
    return { account: ctx.alias, file };
  },
  async rename_file(ctx, args) {
    const resource = await change(ctx, "PATCH", `/files/${segment(args.file_id)}`, { name: args.name });
    const file = item(resource, ctx);
    if (file.id !== args.file_id) throw new ToolError("Zoho WorkDrive returned a different file.");
    return { account: ctx.alias, file };
  },
  async move_file(ctx, args) {
    const resource = await change(ctx, "PATCH", `/files/${segment(args.file_id)}`, { parent_id: id(args.folder_id) });
    const file = item(resource, ctx);
    if (file.id !== args.file_id) throw new ToolError("Zoho WorkDrive returned a different file.");
    return { account: ctx.alias, file };
  },
  async trash_file(ctx, args) {
    const resource = await change(ctx, "PATCH", `/files/${segment(args.file_id)}`, { status: "51" });
    if (resource.id !== args.file_id || Number(resource.attributes?.status) !== 51) throw new ToolError("Zoho WorkDrive did not confirm the file was trashed. Check it before trying again.");
    return { account: ctx.alias, file_id: args.file_id, trashed: true };
  },
  async share_file(ctx, args) {
    const fileId = segment(args.file_id);
    const seq = sequence(ctx, 1 + args.with.length);
    const file = item(one((await seq.get(`/files/${fileId}`)).data, "files"), ctx);
    if (file.id !== args.file_id) throw new ToolError("Zoho WorkDrive returned a different file.");
    const role = args.role === "writer" ? 5 : file.kind === "folder" ? 6 : 34;
    const shared: string[] = [];
    for (const email of args.with) {
      try {
        const body = { data: { type: "permissions", attributes: { resource_id: args.file_id, email_id: email, shared_type: "personal", role_id: String(role), send_notification_mail: args.notify } } };
        const response = await ctx.zoho!.request<ObjectValue>("workdrive", "POST", "/permissions", { body, once: true });
        const permission = one(response.data, "permissions");
        if (permission.attributes?.email_id !== email || Number(permission.attributes?.role_id) !== role || permission.attributes?.resource_id !== args.file_id) throw new ToolError("Zoho did not confirm the requested share.");
        shared.push(email);
      } catch (e) {
        if (shared.length) throw new ToolError(`Zoho sharing stopped after ${shared.length} confirmed shares. Check file access before retrying.`);
        throw e;
      }
    }
    return { account: ctx.alias, file_id: args.file_id, shared_with: shared, role: args.role, notified: args.notify, note: "WorkDrive documents this endpoint for individual team members; external access depends on the organisation's settings." };
  },
};
