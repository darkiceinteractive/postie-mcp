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
    expect(rows.read_file.requiredScopes?.("zoho", {})).toEqual([FILE_SCOPES.zoho.download]);
    expect(rows.trash_file.zohoScope).toBe(FILE_SCOPES.zoho.update);
  });

  it("downloads a checked file and refuses oversize or mismatched metadata", async () => {
    const f = fake(path => path === "/files/doc" ? { data: file("doc") } : { bytes: new TextEncoder().encode("hello").buffer });
    const result = await zohoWorkdrive.read_file(f.ctx, { account: "test", file_id: "doc", as_text: true });
    expect(result).toMatchObject({ file_id: "doc", size: 5 });
    expect("text" in result && result.text).toContain("hello");
    expect(f.request.mock.calls[1][0]).toBe("workdrive-download");
    const large = fake(() => ({ data: resource("doc", "files", { name: "doc", type: "file", storage_info: { size_in_bytes: 9_000_000 } }) }));
    await expect(zohoWorkdrive.read_file(large.ctx, { account: "test", file_id: "doc", as_text: false })).rejects.toThrow("over");
    expect(large.request).toHaveBeenCalledTimes(1);
    const other = fake(() => ({ data: file("other") }));
    await expect(zohoWorkdrive.read_file(other.ctx, { account: "test", file_id: "doc", as_text: false })).rejects.toThrow("requested file");
  });

  it("uses the documented trash action and verifies its response", async () => {
    const f = fake(() => ({ data: resource("doc", "files", { status: 51 }) }));
    expect(await zohoWorkdrive.trash_file(f.ctx, { account: "test", file_id: "doc" })).toMatchObject({ trashed: true });
    expect(f.request).toHaveBeenCalledWith("workdrive", "PATCH", "/files/doc", { body: { data: { attributes: { status: "51" }, type: "files" } }, once: true });
    const wrong = fake(() => ({ data: resource("doc", "files", { status: 1 }) }));
    await expect(zohoWorkdrive.trash_file(wrong.ctx, { account: "test", file_id: "doc" })).rejects.toThrow("did not confirm");
  });

  it("searches the account's discovered teams with a separate search scope", async () => {
    const f = fake(path => path === "/users/123/teams" ? { data: [resource("team", "teams")] } : { data: [file("doc")] });
    const result = await zohoWorkdrive.search_files(f.ctx, { account: "test", query: "hello", max_results: 20 });
    expect(result.files[0].id).toBe("doc");
    expect(f.request).toHaveBeenLastCalledWith("workdrive", "GET", "/teams/team/records", { query: { "search[all]": "hello", "page[limit]": 50, "page[offset]": 0 }, retryOnThrottle: false });
    const invalid = fake(path => path === "/users/123/teams" ? { data: [resource("team", "teams")] } : { data: [resource("doc", "files", {})] });
    await expect(zohoWorkdrive.search_files(invalid.ctx, { account: "test", query: "x", max_results: 20 })).rejects.toThrow("invalid file details");
  });

  it("uploads without replacing an existing name, then reads the returned file", async () => {
    const f = fake(path => path === "/upload" ? { data: [{ attributes: { resource_id: "doc" } }] } : { data: file("doc") });
    expect((await zohoWorkdrive.upload_file(f.ctx, { account: "test", parent_id: "folder", name: "doc.txt", content: "hello", encoding: "text" })).file.id).toBe("doc");
    const options = f.request.mock.calls[0][3] as unknown as { multipart: FormData; once: boolean };
    expect(options.multipart.get("override-name-exist")).toBe("false");
    expect(options.multipart.get("parent_id")).toBe("folder");
    expect(options.once).toBe(true);
    const bad = fake(() => ({ data: [] }));
    await expect(zohoWorkdrive.upload_file(bad.ctx, { account: "test", parent_id: "folder", name: "doc.txt", content: "hello", encoding: "text" })).rejects.toThrow("did not confirm");
  });

  it("shares with individually specified members and checks the returned permission", async () => {
    const f = fake(path => path === "/files/doc" ? { data: file("doc") } : { data: [resource("perm-1", "permissions", { email_id: "a@example.test", role_id: 34, resource_id: "doc" })] });
    const result = await zohoWorkdrive.share_file(f.ctx, { account: "test", file_id: "doc", with: ["a@example.test"], role: "reader", notify: false });
    expect(result.shared_with).toEqual(["a@example.test"]);
    expect(f.request).toHaveBeenLastCalledWith("workdrive", "POST", "/permissions", { body: { data: { type: "permissions", attributes: { resource_id: "doc", email_id: "a@example.test", shared_type: "personal", role_id: "34", send_notification_mail: false } } }, once: true });
    const bad = fake(path => path === "/files/doc" ? { data: file("doc") } : { data: [] });
    await expect(zohoWorkdrive.share_file(bad.ctx, { account: "test", file_id: "doc", with: ["a@example.test"], role: "reader", notify: false })).rejects.toThrow();
  });
});
