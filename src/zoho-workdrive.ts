import type { FileArgs, FileHandlers, FileItem, FileSharing } from "./files-tools";
import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { ZohoError } from "./zoho-client";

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
const moreLink = (body: ObjectValue) => object(body.links) && (Boolean(body.links.next) || (object(body.links.cursor) && body.links.cursor.has_next === true));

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
        if (e instanceof ZohoError) throw new ToolError(`Zoho WorkDrive could not read that resource (status ${e.status})`);
        throw e;
      }
    },
  };
}

function item(r: Resource, zuid: string | undefined): FileItem {
  const a = r.attributes!;
  const kind = a.type === "folder" || a.is_folder === true ? "folder" : a.type === "file" || a.is_folder === false ? "file" : null;
  if (!kind || typeof a.name !== "string") throw new ToolError("Zoho WorkDrive returned invalid file details");
  const storage = object(a.storage_info) ? a.storage_info : {};
  const size = typeof storage.size_in_bytes === "number" && Number.isSafeInteger(storage.size_in_bytes) && storage.size_in_bytes >= 0 ? storage.size_in_bytes : null;
  const ownerId = typeof a.owner === "string" ? a.owner : null;
  return {
    id: r.id, name: a.name, kind, mime_type: typeof a.mime_type === "string" ? a.mime_type : "",
    size: kind === "folder" ? null : size,
    created: timestamp(a.created_time_in_millisecond), modified: timestamp(a.modified_time_in_millisecond),
    parent_id: typeof a.parent_id === "string" && a.parent_id ? id(a.parent_id) : null,
    web_link: typeof a.permalink === "string" && /^https:\/\//i.test(a.permalink) ? a.permalink : "",
    shared: null, owned_by_me: ownerId && zuid ? ownerId === zuid : null,
    owner: typeof a.created_by === "string" && ownerId === String(a.creator) ? a.created_by : "",
  };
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

export const zohoWorkdrive: Pick<FileHandlers, "list_folder" | "get_file"> = {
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
      files.push(...data.map((r) => item(r, ctx.zoho?.zuid)));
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
    const file = item(one((await seq.get(`/files/${fileId}`)).data, "files"), ctx.zoho?.zuid);
    if (file.id !== args.file_id) throw new ToolError("Zoho WorkDrive returned a different file");
    const body = await seq.get(`/files/${fileId}/permissions`);
    const permissions = resources(body.data, "permissions").filter(p => {
      const expired = p.attributes!.is_expired;
      return expired === undefined || expired === false || expired === "false";
    });
    const sharing: FileSharing[] = [];
    for (const p of permissions.slice(0, 100)) {
      const a = p.attributes!;
      if (a.shared_type !== "personal" || typeof a.email_id !== "string" || !a.email_id || a.email_id.length > 320) continue;
      const role = Number(a.role_id);
      const mapped = role === 5 ? "writer" : role === 34 || (role === 6 && file.kind === "folder") ? "reader" : role === 6 && file.kind === "file" ? "commenter" : null;
      if (mapped) sharing.push({ type: "user", who: a.email_id, role: mapped });
    }
    return { account: ctx.alias, file: { ...file, shared: permissions.length ? true : null, sharing, sharing_truncated: true as const, sharing_note: "Direct user shares shown where their roles are recognised. Team, inherited and external-link access may also exist." } };
  },
};
