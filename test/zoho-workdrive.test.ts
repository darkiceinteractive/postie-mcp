import { describe, expect, it, vi } from "vitest";
import { zohoWorkdrive } from "../src/zoho-workdrive";
import { fileTools, FILE_SCOPES } from "../src/files-tools";
import { googleDrive } from "../src/google-drive";
import { oneDrive } from "../src/onedrive";
import type { ToolCtx } from "../src/tools";

const resource = (id: string, type: string, attributes: Record<string, unknown> = {}) => ({ id, type, attributes });
const file = (id: string) => resource(id, "files", { name: id, type: "file", owner: "123", creator: "123", created_by: "Owner", created_time_in_millisecond: 1700000000000, modified_time_in_millisecond: 1700000000000, storage_info: { size_in_bytes: 12 } });
function fake(respond: (path: string, query?: Record<string, unknown>) => unknown, callBudget = 10) {
  const request = vi.fn(async (_service: string, _method: string, path: string, opts?: { query?: Record<string, unknown> }) => respond(path, opts?.query));
  return { request, ctx: { zoho: { request, zuid: "123" }, provider: "zoho", alias: "test", callBudget } as unknown as ToolCtx };
}

describe("Zoho WorkDrive", () => {
  it("lists an explicitly named folder with bounded offset pages", async () => {
    const f = fake((_path, q) => ({ data: Number(q?.["page[offset]"]) === 0 ? Array.from({ length: 50 }, (_, i) => file(`f${i}`)) : [file("last")] }));
    const result = await zohoWorkdrive.list_folder(f.ctx, { account: "test", folder_id: "folder", max_results: 50 });
    expect(result.files).toHaveLength(50);
    expect(result.more).toBe(true);
    expect(f.request).toHaveBeenCalledTimes(2);
    expect(f.request.mock.calls[1][3]?.query).toEqual({ "page[offset]": 50, "page[limit]": 50 });
    expect(result.files[0]).toMatchObject({ owned_by_me: true, shared: null, size: 12 });
  });

  it("resolves a single team's My Folders and refuses ambiguous teams", async () => {
    const f = fake((path) => {
      if (path === "/users/123/teams") return { data: resource("team", "teams") };
      if (path === "/teams/team/currentuser") return { data: [resource("member", "users")] };
      if (path === "/users/member/privatespace") return { data: [resource("space", "privatespace")] };
      if (path === "/privatespace/space/files") return { data: [file("child")] };
      throw Error("unexpected path");
    });
    expect((await zohoWorkdrive.list_folder(f.ctx, { account: "test", max_results: 50 })).folder_id).toBeNull();
    const ambiguous = fake(() => ({ data: [resource("a", "teams"), resource("b", "teams")] }));
    await expect(zohoWorkdrive.list_folder(ambiguous.ctx, { account: "test", max_results: 50 })).rejects.toThrow("folder_id");
    expect(ambiguous.request).toHaveBeenCalledTimes(1);
  });

  it("returns recognised direct permissions and explicitly marks sharing incomplete", async () => {
    const f = fake((path) => path === "/files/doc" ? { data: file("doc") } : { data: [
      resource("p1", "permissions", { shared_type: "personal", email_id: "a@example.test", role_id: 5 }),
      resource("p2", "permissions", { shared_type: "personal", email_id: "b@example.test", role_id: 6 }),
      resource("p3", "permissions", { shared_type: "teammembers", role_id: 4 }),
    ] });
    const result = await zohoWorkdrive.get_file(f.ctx, { account: "test", file_id: "doc" });
    expect(result.file.sharing).toEqual([{ type: "user", who: "a@example.test", role: "writer" }, { type: "user", who: "b@example.test", role: "commenter" }]);
    expect(result.file.sharing_truncated).toBe(true);
    expect(result.file.sharing_note).toContain("external-link");
  });

  it("does not count expired permissions as active shares", async () => {
    const f = fake(path => path === "/files/doc" ? { data: file("doc") } : { data: [
      resource("p1", "permissions", { shared_type: "personal", email_id: "a@example.test", role_id: 5, is_expired: true }),
      resource("p2", "permissions", { shared_type: "personal", email_id: "b@example.test", role_id: 6, is_expired: "true" }),
    ] });
    const result = await zohoWorkdrive.get_file(f.ctx, { account: "test", file_id: "doc" });
    expect(result.file).toMatchObject({ shared: null, sharing: [], sharing_truncated: true });
  });

  it("fails closed on invalid identifiers, response errors and insufficient budget", async () => {
    const f = fake(() => ({ errors: [{ title: "refused" }] }), 1);
    await expect(zohoWorkdrive.get_file(f.ctx, { account: "test", file_id: "doc" })).rejects.toThrow("Not enough requests");
    await expect(zohoWorkdrive.list_folder(f.ctx, { account: "test", folder_id: "..", max_results: 50 })).rejects.toThrow("invalid identifier");
    expect(f.request).not.toHaveBeenCalled();
    await expect(zohoWorkdrive.list_folder(f.ctx, { account: "test", folder_id: "doc", max_results: 50 })).rejects.toThrow("invalid response");
  });

  it("adds read handlers and requires discovery scopes only for the root", () => {
    const rows = Object.fromEntries(fileTools({ google: googleDrive, microsoft: oneDrive, zoho: zohoWorkdrive }).map((r) => [r.name, r]));
    expect(rows.get_file.zohoScope).toBe(FILE_SCOPES.zoho.read);
    expect(rows.list_folder.requiredScopes?.("zoho", {})).toEqual([FILE_SCOPES.zoho.users, FILE_SCOPES.zoho.team]);
    expect(rows.list_folder.requiredScopes?.("zoho", { folder_id: "folder" })).toEqual([]);
    expect(rows.read_file.zoho).toBeUndefined();
  });
});
