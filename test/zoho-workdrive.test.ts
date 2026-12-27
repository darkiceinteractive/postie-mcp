import { describe, expect, it, vi } from "vitest";
import { zohoWorkdrive } from "../src/zoho-workdrive";
import { fileTools, FILE_SCOPES } from "../src/files-tools";
import { googleDrive } from "../src/google-drive";
import { oneDrive } from "../src/onedrive";
import { ZohoError } from "../src/zoho-client";
import type { ToolCtx } from "../src/tools";
import { zohoFake, zohoPrivateSpace, zohoResource } from "./fake-zoho";
import { respond } from "./live/local-fakes";

const resource = (id: string, type: string, attributes: Record<string, unknown> = {}) => ({ id, type, attributes });
const file = (id: string) => zohoResource(123, id, { created_time_in_millisecond: 1700000000000, modified_time_in_millisecond: 1700000000000, storage_info: { size_in_bytes: 12 } });
function fake(respond: (path: string, query?: Record<string, unknown>) => unknown, callBudget = 10) {
  const request = vi.fn(async (_service: string, _method: string, path: string, opts?: { query?: Record<string, unknown> }) => respond(path, opts?.query));
  return { request, ctx: { zoho: { request, zuid: "123" }, provider: "zoho", alias: "test", email: "owner@example.test", callBudget } as unknown as ToolCtx };
}

describe("Zoho WorkDrive", () => {
  it("lists an explicitly named folder with bounded offset pages", async () => {
    const f = fake((_path, q) => ({ data: Number(q?.["page[offset]"]) === 0 ? Array.from({ length: 50 }, (_, i) => file(`f${i}`)) : [file("last")] }));
    const result = await zohoWorkdrive.list_folder(f.ctx, { account: "test", folder_id: "folder", max_results: 50 });
    expect(result.files).toHaveLength(50);
    expect(result.more).toBe(true);
    expect(f.request).toHaveBeenCalledTimes(2);
    expect(f.request.mock.calls[1][3]?.query).toEqual({ "page[offset]": 50, "page[limit]": 50 });
    expect(result.files[0]).toMatchObject({ owned_by_me: null, owner: "", shared: null, size: 12 });
  });

  it("resolves a single team's My Folders and refuses ambiguous teams", async () => {
    const f = fake((path) => {
      if (path === "/users/123/teams") return { data: resource("team", "teams") };
      if (path === "/teams/team/currentuser") return { data: [resource("member", "users")] };
      if (path === "/users/member/privatespace") return { data: [resource("space", "privatespace")] };
      if (path === "/privatespace/space/files") return { data: [file("child"), zohoResource(123, "elsewhere", { library_id: "other" })] };
      throw Error("unexpected path");
    });
    const top = await zohoWorkdrive.list_folder(f.ctx, { account: "test", max_results: 50 });
    expect(top.folder_id).toBeNull();
    expect(top.files).toMatchObject([{ owned_by_me: true, owner: "owner@example.test" }, { owned_by_me: null, owner: "" }]);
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

  it("counts a permission as active unless its is_expired is true", async () => {
    for (const is_expired of [undefined, null, false, 0, "", "False"]) {
      const f = fake(path => path === "/files/doc" ? { data: file("doc") } : { data: [resource("p1", "permissions", { shared_type: "personal", email_id: "a@example.test", role_id: 5, is_expired })] });
      const result = await zohoWorkdrive.get_file(f.ctx, { account: "test", file_id: "doc" });
      expect(result.file, String(is_expired)).toMatchObject({ shared: true, sharing: [{ who: "a@example.test" }] });
    }
  });

  it("reports My Folders as a folder that is not shared", async () => {
    const entry = { share_to: "123", role_id: 0, shared_type: "zz", is_expired: false };
    const f = fake(path => path === "/files/space" ? { data: zohoPrivateSpace(123) } : { data: [resource("p1", "permissions", entry)] });
    expect((await zohoWorkdrive.get_file(f.ctx, { account: "test", file_id: "space" })).file).toMatchObject({ kind: "folder", size: null, shared: null, sharing: [] });
    const other = fake(path => path === "/files/space" ? { data: zohoPrivateSpace(123) } : { data: [resource("p1", "permissions", entry), resource("p2", "permissions", { ...entry, share_to: "999" })] });
    expect((await zohoWorkdrive.get_file(other.ctx, { account: "test", file_id: "space" })).file.shared).toBe(true);
  });

  it("gives the local live runs the user's own entry for My Folders, as the real service does", async () => {
    const { zuid } = zohoFake.mailbox("z@example.test");
    const read = async (id: string) => (await (await respond(new Request(`https://www.zohoapis.com.au/workdrive/api/v1/files/${id}/permissions`, {
      headers: { authorization: "Zoho-oauthtoken zat-zrt-z@example.test", accept: "application/vnd.api+json" },
    }))).json() as { data: { attributes: unknown }[] }).data;
    expect(await read("space")).toMatchObject([{ attributes: { share_to: String(zuid), is_expired: false } }]);
    expect(await read("folder")).toEqual([]);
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

describe("Zoho WorkDrive destination folders", () => {
  const share = (email_id: string, more: Record<string, unknown> = {}) => resource("p1", "permissions", { shared_type: "personal", email_id, role_id: 5, ...more });
  const look = async (attributes: Record<string, unknown>, shares: unknown[] = [], links: Record<string, unknown>[] = [], library: unknown = zohoPrivateSpace(123), further: Record<string, unknown> = {}) => {
    const f = fake((path) => {
      if (path === "/files/dir") return { data: zohoResource(123, "dir", { type: "folder", ...attributes }) };
      if (path === "/files/dir/permissions") return { data: shares, links: further.permissions };
      if (path === "/files/dir/links") return { data: links.map((a) => resource("l1", "links", a)), links: further.links };
      if (path === "/files/space" && library instanceof Error) throw library;
      if (path === "/files/space" && library) return { data: library };
      throw new ZohoError(404, "not found");
    }, 4);
    return zohoWorkdrive.destination(f.ctx, "dir");
  };

  it("reports a folder that is shared, or not in the account's own private space", async () => {
    expect(await look({})).toBe(false);
    expect(await look({}, [share("owner@example.test"), share("a@example.test", { is_expired: true })])).toBe(false);
    expect(await look({}, [share("a@example.test")])).toBe(true);
    expect(await look({}, [resource("p2", "permissions", { shared_type: "teammembers", role_id: 4 })])).toBe(true);
    expect(await look({}, [], [], zohoResource(123, "space", { type: "teamfolder" }))).toBe(true);
    expect(await look({}, [], [], zohoPrivateSpace(999))).toBe(true);
    expect(await look({}, [], [], null)).toBe(true);
    expect(await look({ library_id: undefined })).toBe(true);
    expect(await look({}, [], [], { ...zohoPrivateSpace(123), id: "another" })).toBe(true);
    expect(await look({}, [], [], resource("space", "teamfolders", { name: "Team" }))).toBe(true);
  });

  it.each([[null], [0], [""], ["False"]])("counts a share or link whose is_expired is %j as live", async (is_expired) => {
    expect(await look({}, [share("a@example.test", { is_expired })])).toBe(true);
    expect(await look({}, [], [{ is_expired, role_id: 34 }])).toBe(true);
  });

  it("reports a folder whose permissions or links have a further page", async () => {
    const page = { cursor: { has_next: true, next: "https://www.zohoapis.test/next" } };
    const last = { cursor: { has_next: false } };
    expect(await look({}, [share("owner@example.test")], [], undefined, { permissions: page })).toBe(true);
    expect(await look({}, [], [{ is_expired: true }], undefined, { links: page })).toBe(true);
    expect(await look({}, [], [], undefined, { permissions: last, links: last })).toBe(false);
  });

  it.each([
    ["the user id alone", { share_to: "123", shared_type: "zz" }, false],
    ["the user id with an empty address", { share_to: "123", email_id: "", shared_type: "zz" }, false],
    ["the user id and address", { share_to: "123", email_id: "Owner@Example.test", shared_type: "personal" }, false],
    ["a group with the user's address", { share_to: "org-456", email_id: "owner@example.test", shared_type: "groupmembers" }, true],
    ["a group known only by the user's address", { email_id: "owner@example.test", shared_type: "groupmembers" }, true],
    ["the user id with another address", { share_to: "123", email_id: "a@example.test", shared_type: "personal" }, true],
    ["the user id with details of someone else", { share_to: "123", share_to_entity_info: { email_id: "a@example.test" }, shared_type: "personal" }, true],
    ["nobody", { shared_type: "personal" }, true],
  ])("tells the user's own entry from a share when it names %s", async (_what, entry, shared) => {
    expect(await look({}, [resource("p1", "permissions", entry)])).toBe(shared);
  });

  it.each([401, 429, 500, 503])("passes on a %i from the library lookup instead of calling the folder shared", async (status) => {
    await expect(look({}, [], [], new ZohoError(status, "refused"))).rejects.toThrow(`status ${status}`);
  });

  it.each([403, 404])("takes a library that answers %i as not the user's own", async (status) => {
    expect(await look({}, [], [], new ZohoError(status, "refused"))).toBe(true);
  });

  it("reports a folder with no direct shares that is published or has a live external link", async () => {
    for (const is_published of [true, "true", "True", 1, "1"]) expect(await look({ is_published }), JSON.stringify(is_published)).toBe(true);
    for (const is_published of [undefined, false, "false", "False", 0, "0"]) expect(await look({ is_published }), JSON.stringify(is_published)).toBe(false);
    expect(await look({ is_published: false }, [], [{ is_expired: false, role_id: 34 }])).toBe(true);
    expect(await look({}, [], [{ is_expired: true }, { is_expired: "true" }])).toBe(false);
  });

  it("asks for Share for a Team Folder, whether WorkDrive describes it as one or can only list it", async () => {
    const typed = fake(() => ({ data: resource("team", "teamfolders", { name: "Team" }) }));
    expect(await zohoWorkdrive.destination(typed.ctx, "team")).toBe(true);
    for (const status of [403, 404]) {
      const listed = fake((path) => { if (path === "/files/team/files") return { data: [] }; throw new ZohoError(status, "refused"); });
      expect(await zohoWorkdrive.destination(listed.ctx, "team")).toBe(true);
    }
    expect(await look({ type: "teamfolder", is_folder: false, library_id: undefined, extn: "" })).toBe(true);
  });

  it("takes the account's own top folder as private, and nobody else's", async () => {
    const top = (zuid: number) => fake((path) => ({ data: path === "/files/space" ? zohoPrivateSpace(zuid) : [] })).ctx;
    expect(await zohoWorkdrive.destination(top(123), "space")).toBe(false);
    expect(await zohoWorkdrive.destination(top(999), "space")).toBe(true);
  });

  it("does not take a folder it can neither read nor list for a Team Folder", async () => {
    const gone = fake(() => { throw new ZohoError(404, "not found"); });
    await expect(zohoWorkdrive.destination(gone.ctx, "gone")).rejects.toThrow("status 404");
  });

  it.each([
    ["status 401", new ZohoError(401, "x")], ["status 429", new ZohoError(429, "x")], ["status 500", new ZohoError(500, "x")], ["status 503", new ZohoError(503, "x")],
    ["timed out", new DOMException("Provider request timed out", "TimeoutError")],
  ])("passes on %s from the first read instead of calling the folder shared", async (text, fault) => {
    const f = fake((path) => { if (path === "/files/dir") throw fault; return { data: [] }; });
    await expect(zohoWorkdrive.destination(f.ctx, "dir")).rejects.toThrow(text);
    expect(f.request).toHaveBeenCalledTimes(1);
  });

  it("refuses a folder in the trash and a file given as a folder", async () => {
    await expect(look({ status: "51" })).rejects.toThrow("in the trash");
    await expect(look({ type: "file", is_folder: false })).rejects.toThrow("not a folder");
    await expect(look({ type: "image", is_folder: false, extn: "jpg" })).rejects.toThrow("not a folder");
  });

  it("refuses non-UTF-8 text rather than replacing characters", async () => {
    const f = fake(path => path === "/files/doc" ? { data: file("doc") } : { bytes: new Uint8Array([0x63, 0xe9]).buffer });
    await expect(zohoWorkdrive.read_file(f.ctx, { account: "test", file_id: "doc", as_text: true })).rejects.toThrow("not UTF-8");
  });
});
