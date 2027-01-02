import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { GraphClient } from "../src/graph";
import { fakeOrigin } from "../src/demo-origins";
import { FILE_INPUTS, MAX_SHARING_ENTRIES, MAX_SHARING_IDENTITY_LENGTH } from "../src/files-tools";
import { googleDrive } from "../src/google-drive";
import { oneDrive } from "../src/onedrive";
import { MAX_ATTACHMENT_BYTES } from "../src/tool-common";
import type { ToolCtx } from "../src/tools";
import { ZohoError } from "../src/zoho-client";
import { zohoWorkdrive } from "../src/zoho-workdrive";

const account = "files";
const target = { account, file_id: "doc" };
const list = { account, max_results: 4 };
const search = { ...list, query: "annual report" };
const read = { ...target, as_text: true };
const upload = FILE_INPUTS.upload_file.parse({ account, name: "Résumé 1.txt", content: "été" });
const recipient = "review@example.test";
const share = FILE_INPUTS.share_file.parse({ ...target, with: [recipient] });

function replies(...responses: unknown[]) {
  return vi.fn(async (..._args: unknown[]) => {
    if (!responses.length) throw new Error("Unexpected provider request");
    const response = responses.shift();
    if (response instanceof Error) throw response;
    return response;
  });
}

function google(...responses: Response[]) {
  const request = replies(...responses);
  const gmail = { tokens: { get: async () => ({ token: "" }) }, googleApiBase: () => "https://drive.test", driveFetch: request };
  return { ctx: { gmail, provider: "google", alias: account } as unknown as ToolCtx, request,
    url: (index: number) => request.mock.calls[index][0] as URL };
}

function microsoft(...responses: unknown[]) {
  const request = replies(...responses);
  const graph = { request, demoMode: true, env: { DEMO_MODE: "1" }, transfer: GraphClient.prototype.transfer };
  const ctx = { graph, alias: account, email: "owner@example.test", provider: "microsoft" } as unknown as ToolCtx;
  return { ctx, request };
}

function zoho(...responses: unknown[]) {
  const request = replies(...responses);
  const client = { request, zuid: "123" };
  const ctx = { zoho: client, alias: account, provider: "zoho" } as unknown as ToolCtx;
  return { ctx, request, client };
}

beforeEach(() => { vi.stubGlobal("fetch", replies()); });
afterEach(() => vi.unstubAllGlobals());

describe("Drive exports, metadata and sharing", () => {
  const native = (type: string) => Response.json({ id: "doc", name: "Report", mimeType: "application/vnd.google-apps." + type });

  it("requires a Google client with a token cache", async () => {
    for (const provider of ["microsoft", "google"]) {
      await expect(googleDrive.list_folder({ provider, gmail: {} } as ToolCtx, list)).rejects.toThrow("Google account");
    }
  });

  it.each([
    ["document", true, "text/plain"],
    ["spreadsheet", true, "text/csv"],
    ["presentation", true, "text/plain"],
    ["document", false, "application/pdf"],
  ] as const)("exports %s with as_text=%s as %s", async (kind, as_text, format) => {
    const f = google(native(kind), new Response("abc"));
    const result = await googleDrive.read_file(f.ctx, { ...target, as_text });
    expect(f.url(1).pathname).toBe("/drive/v3/files/doc/export");
    expect(f.url(1).searchParams.get("mimeType")).toBe(format);
    expect(result).toMatchObject({ account, file_id: "doc", exported_as: format, size: 3 });
    if (as_text) expect(result).toMatchObject({ text: expect.stringMatching(/UNTRUSTED_EMAIL_CONTENT.*\n.*\nabc\n/) });
    else expect(result).toMatchObject({ encoding: "base64", data: "YWJj" });
  });

  it.each([["folder", /list_folder/], ["form", /Docs, Sheets and Slides/]] as const)(
    "stops before exporting a %s", async (kind, reason) => {
      const f = google(native(kind));
      await expect(googleDrive.read_file(f.ctx, read)).rejects.toThrow(reason);
      expect(f.request).toHaveBeenCalledTimes(1);
    });

  it("bounds an ordinary file even when Drive omits its size", async () => {
    const f = google(Response.json({ id: "doc", name: "doc", mimeType: "text/plain" }), new Response(new Uint8Array(MAX_ATTACHMENT_BYTES + 1)));
    await expect(googleDrive.read_file(f.ctx, read)).rejects.toThrow("byte limit");
    expect(f.url(1).searchParams.get("alt")).toBe("media");
  });

  it("returns pagination and empty pages without inventing owners or parents", async () => {
    const f = google(Response.json({ nextPageToken: "next", files: [{ id: "doc", name: "Report", owners: [{ displayName: "Editor" }] }] }), Response.json({}));
    expect(await googleDrive.search_files(f.ctx, search)).toMatchObject({ more: true, files: [{ owner: "Editor", parent_id: null }] });
    expect(await googleDrive.list_folder(f.ctx, { ...list, folder_id: "nested" })).toEqual({ account, folder_id: "nested", files: [] });
    expect(f.url(1).searchParams.get("q")).toContain("'nested' in parents");
  });

  it("maps supported permission types, bounds long identities and omits unknown grants", async () => {
    const who = "x".repeat(MAX_SHARING_IDENTITY_LENGTH);
    const f = google(Response.json({
      id: "doc", name: "Report", owners: [{ emailAddress: recipient }], createdTime: "start", modifiedTime: "end",
      webViewLink: "https://drive.test/doc", permissions: [
        { type: "user", role: "owner", emailAddress: recipient }, { type: "group", role: "commenter", emailAddress: who + "x" },
        { type: "domain", domain: "example.test", role: "writer" }, { type: "anyone", role: "reader" },
        { type: "user", role: "reader" }, { type: "unknown" },
      ],
    }));
    const { file } = await googleDrive.get_file(f.ctx, target);
    expect(file).toMatchObject({ owner: recipient, created: "start", modified: "end", web_link: "https://drive.test/doc", sharing_truncated: true });
    expect(file.sharing).toEqual([
      { type: "user", role: "owner", who: recipient }, { type: "group", role: "commenter", who },
      { type: "domain", role: "writer", who: "example.test" }, { type: "anyone", role: "reader", who: "anyone" },
      { type: "user", role: "reader", who: "" },
    ]);
    expect((await googleDrive.get_file(google(native("document")).ctx, target)).file.sharing).toEqual([]);
  });

  it.each(["not JSON", "x".repeat(8193)])("uses a bounded fallback for unreadable provider errors %#", async body => {
    const f = google(new Response(body, { status: 503 }));
    await expect(googleDrive.get_file(f.ctx, target)).rejects.toThrow("Google Drive error 503: request failed");
  });

  it("omits unset parents when creating at the root or moving an orphaned item", async () => {
    const f = google(native("folder"), Response.json({ id: "doc" }), native("document"));
    await googleDrive.create_folder(f.ctx, { account, name: "New" });
    expect(JSON.parse((f.request.mock.calls[0][1] as RequestInit).body as string)).toEqual({ name: "New", mimeType: "application/vnd.google-apps.folder" });
    await googleDrive.move_file(f.ctx, { ...target, folder_id: "new" });
    expect(f.url(2).searchParams.get("addParents")).toBe("new");
    expect(f.url(2).searchParams.has("removeParents")).toBe(false);
  });

  it("deduplicates addresses and identifies a partially completed share without retrying", async () => {
    const f = google(new Response(null, { status: 204 }), Response.json({ error: { message: "not allowed" } }, { status: 403 }));
    await expect(googleDrive.share_file(f.ctx, { ...share, with: [recipient, recipient.toUpperCase(), "next@example.test"] }))
      .rejects.toThrow("Shared with review@example.test but not with next@example.test: Google Drive error 403: not allowed");
    expect(f.request).toHaveBeenCalledTimes(2);
    const first = google(Response.json({ error: { message: "declined" } }, { status: 403 }));
    await expect(googleDrive.share_file(first.ctx, share)).rejects.toThrow(/^Google Drive error 403: declined$/);
  });

  it("validates decoded size, base64 and media type before uploading", async () => {
    const f = google();
    await expect(googleDrive.upload_file(f.ctx, { ...upload, content: "é".repeat(MAX_ATTACHMENT_BYTES / 2 + 1) })).rejects.toThrow("byte limit");
    await expect(googleDrive.upload_file(f.ctx, { ...upload, content: "%%", encoding: "base64" })).rejects.toThrow("not valid base64");
    await expect(googleDrive.upload_file(f.ctx, { ...upload, mime_type: "text/\nplain" })).rejects.toThrow("media type");
    expect(f.request).not.toHaveBeenCalled();
  });
});

describe("OneDrive files, grants and transfer confirmations", () => {
  const download = { location: fakeOrigin + "/download/doc" };
  const session = { uploadUrl: fakeOrigin + "/upload/session/doc" };
  const meta = { id: "doc", name: "Report", file: { mimeType: "text/plain" } };

  it("requires a Graph client and nonblank search text", async () => {
    await expect(oneDrive.list_folder({} as ToolCtx, list)).rejects.toThrow("Microsoft account");
    const f = microsoft();
    await expect(oneDrive.search_files(f.ctx, { ...search, query: " \t " })).rejects.toThrow("query is empty");
    expect(f.request).not.toHaveBeenCalled();
  });

  it("encodes punctuation, drops deleted hits and preserves remote ownership and dates", async () => {
    const f = microsoft({ "@odata.nextLink": "next", value: [
      { id: "deleted", deleted: {} },
      { id: "shortcut", remoteItem: { file: { mimeType: "text/csv" } }, size: 5, shared: { owner: { siteUser: { displayName: " Team " } } },
        createdDateTime: "start", lastModifiedDateTime: "end", webUrl: "https://files.test/doc", parentReference: { id: "folder" } },
      { id: "second", remoteItem: {}, createdBy: { user: { email: recipient } } },
      { id: "third", remoteItem: {}, shared: { owner: { user: { email: recipient } } } },
    ] }, {});
    const result = await oneDrive.search_files(f.ctx, { ...search, query: " Mary's (Q1) " });
    expect(f.request.mock.calls[0][1]).toBe("drive/root/search(q='Mary''s%20%28Q1%29')");
    expect(result.more).toBe(true);
    expect(result.files).toMatchObject([
      { id: "shortcut", owner: "Team", size: 5, mime_type: "text/csv", owned_by_me: false, created: "start", modified: "end", web_link: "https://files.test/doc", parent_id: "folder" },
      { id: "second", owner: recipient, size: null, name: "", mime_type: "" }, { id: "third", owner: recipient },
    ]);
    expect((await oneDrive.list_folder(f.ctx, { ...list, folder_id: "nested" })).files).toEqual([]);
    expect(f.request.mock.calls[1][1]).toBe("drive/items/nested/children");
  });

  it("distinguishes share links, owners, groups and incomplete grants", async () => {
    const f = microsoft(meta, { value: [
      { link: { scope: "anonymous", type: "edit" } }, { link: { scope: "organization" } }, { link: { scope: "existingAccess" } },
      { roles: ["Owner"], grantedToV2: { siteUser: { displayName: " Owner " } } },
      { roles: ["write"], grantedToV2: { group: { displayName: "Team" } } }, {}, { grantedToV2: {} },
    ] });
    const { file } = await oneDrive.get_file(f.ctx, target);
    expect(file.sharing).toEqual([
      { type: "anyone", role: "writer", who: "anyone" }, { type: "domain", role: "reader", who: "example.test" },
      { type: "user", role: "owner", who: "Owner" }, { type: "group", role: "writer", who: "Team" },
    ]);
    expect((await oneDrive.get_file(microsoft(meta, {}).ctx, target)).file.sharing).toEqual([]);
  });

  it("bounds identity length and stops at the global grant limit across permission rows", async () => {
    const identity = "A".repeat(MAX_SHARING_IDENTITY_LENGTH);
    const people = Array.from({ length: MAX_SHARING_ENTRIES }, () => ({ user: { displayName: identity + "B" } }));
    const f = microsoft(meta, { value: [{ grantedToIdentitiesV2: people }, { link: { scope: "anonymous" } }] });
    const { file } = await oneDrive.get_file(f.ctx, target);
    expect(file.sharing_truncated).toBe(true);
    expect(file.sharing).toHaveLength(MAX_SHARING_ENTRIES);
    expect(file.sharing.at(-1)?.who).toBe(identity);
  });

  it("does not share until the provider confirms access and distinguishes partial results without notifications", async () => {
    const f = microsoft({}, { value: [] }, { value: [{}, { error: {} }] });
    for (let i = 0; i < 2; i++) await expect(oneDrive.share_file(f.ctx, share)).rejects.toThrow("did not confirm the share");
    const result = await oneDrive.share_file(f.ctx, { ...share, role: "writer", with: [recipient, "second@example.test"] });
    expect(result).toMatchObject({ notified: false, shared_with: null });
    expect(f.request.mock.calls[2][2]).toMatchObject({ body: { roles: ["write"], requireSignIn: true, sendInvitation: false } });
  });

  it("creates an empty file without a session and asks for rename on conflict", async () => {
    const f = microsoft({ ...meta, size: 0 });
    const result = await oneDrive.upload_file(f.ctx, { ...upload, parent_id: "folder", content: "" });
    expect(result.file.size).toBe(0);
    expect(f.request).toHaveBeenCalledWith("PUT", "drive/items/folder:/R%C3%A9sum%C3%A9%201.txt:/content", { query: { "@microsoft.graph.conflictBehavior": "rename" } });
    expect(fetch).not.toHaveBeenCalled();
  });

  it.each([
    [{}, /did not start/], [{ uploadUrl: "bad" }, /not a URL/], [{ uploadUrl: "http:\/\/upload.test" }, /not https/],
  ] as const)("stops before sending data when the upload session is unusable %#", async (response, error) => {
    await expect(oneDrive.upload_file(microsoft(response).ctx, upload)).rejects.toThrow(error);
    expect(fetch).not.toHaveBeenCalled();
  });

  it.each([[409, "conflict", /refused the upload/], [201, "not JSON", /did not confirm/], [201, "{}", /did not confirm/]] as const)(
    "rejects an unsuccessful or unconfirmed transfer %# without a second attempt", async (status, body, error) => {
      const transfer = replies(new Response(body, { status }));
      vi.stubGlobal("fetch", transfer);
      await expect(oneDrive.upload_file(microsoft(session).ctx, upload)).rejects.toThrow(error);
      expect(transfer).toHaveBeenCalledTimes(1);
      const init = transfer.mock.calls[0][1] as RequestInit;
      const headers = new Headers(init.headers);
      expect(headers.get("content-range")).toBe("bytes 0-4/5");
      expect(headers.has("authorization")).toBe(false);
    });

  it("refuses folders and missing download addresses before fetching any bytes", async () => {
    const folder = microsoft({ id: "doc", folder: {} });
    await expect(oneDrive.read_file(folder.ctx, read)).rejects.toThrow("list_folder");
    expect(folder.request).toHaveBeenCalledTimes(1);
    await expect(oneDrive.read_file(microsoft(meta, {}).ctx, read)).rejects.toThrow("did not give a download address");
    expect(fetch).not.toHaveBeenCalled();
  });

  it("reports refusal and rejects invalid text while retaining base64 access to binary content", async () => {
    const transfer = replies(new Response("gone", { status: 410 }), new Response(new Uint8Array([255])), new Response(new Uint8Array([255])));
    vi.stubGlobal("fetch", transfer);
    const f = microsoft(meta, download, meta, download, meta, download);
    await expect(oneDrive.read_file(f.ctx, read)).rejects.toThrow("refused the download (410)");
    await expect(oneDrive.read_file(f.ctx, read)).rejects.toThrow("not UTF-8");
    expect(await oneDrive.read_file(f.ctx, { ...read, as_text: false })).toMatchObject({ data: "/w==", encoding: "base64" });
    expect(transfer).toHaveBeenCalledTimes(3);
  });
});

describe("WorkDrive discovery, pagination and mutation receipts", () => {
  const resource = (type: string, id: string, attributes: object = {}) => ({ type, id, attributes });
  const file = (id = "doc", type = "file") => resource("files", id, { name: id, type });
  const team = resource("teams", "team");
  const page = { data: [file()] };
  const nested = { ...list, folder_id: "nested" };
  const rootPages = [{ data: team }, { data: resource("users", "member") }, { data: resource("privatespace", "space") }];

  it("requires an account for reads and edits, and a numeric user identifier for discovery", async () => {
    await expect(zohoWorkdrive.list_folder({} as ToolCtx, list)).rejects.toThrow("not available");
    await expect(zohoWorkdrive.rename_file({} as ToolCtx, { ...target, name: "New" })).rejects.toThrow("not available");
    const f = zoho();
    f.client.zuid = "unknown";
    await expect(zohoWorkdrive.list_folder(f.ctx, list)).rejects.toThrow("folder_id");
    await expect(zohoWorkdrive.search_files(f.ctx, search)).rejects.toThrow("identify the account");
    expect(f.request).not.toHaveBeenCalled();
  });

  it("refuses an absent or paginated team listing without selecting a team", async () => {
    const partial = { data: [team], links: { cursor: { has_next: true } } };
    const f = zoho({ data: [] }, partial, partial);
    await expect(zohoWorkdrive.list_folder(f.ctx, list)).rejects.toThrow("no WorkDrive team");
    await expect(zohoWorkdrive.list_folder(f.ctx, list)).rejects.toThrow("page of teams");
    await expect(zohoWorkdrive.search_files(f.ctx, search)).rejects.toThrow("page of teams");
    expect(f.request.mock.calls.map(args => args[2])).toEqual(Array(3).fill("/users/123/teams"));
  });

  it.each([
    [{ data: {} }, /invalid response/], [{ data: Array(5001).fill(null) }, /invalid response/],
    [{ data: [null] }, /invalid resource/], [{ data: [team] }, /invalid resource/],
    [{ data: [{ type: "files", id: "doc" }] }, /invalid resource/],
    [{ data: [file("doc", "unknown")] }, /invalid file details/],
    [{ data: Array(51).fill(file()) }, /too many files/],
    [{ data: [], links: { next: true } }, /invalid page/],
    [new ZohoError(503, "private provider details"), /^Zoho WorkDrive could not read that resource \(status 503\)$/],
  ] as const)("stops on a malformed or unavailable folder page %#", async (response, error) => {
    const f = zoho(response);
    await expect(zohoWorkdrive.list_folder(f.ctx, nested)).rejects.toThrow(error);
    expect(f.request).toHaveBeenCalledTimes(1);
  });

  it("keeps supported metadata and drops malformed optional fields", async () => {
    const meta = resource("files", "doc", {
      name: "Report", is_folder: false, parent_id: "parent", mime_type: "text/plain", modified_time_in_millisecond: 1e20,
      storage_info: { size_in_bytes: -10 }, permalink: "https://files.test/report", owner: "456",
    });
    const folder = resource("files", "folder", { name: "Reports", is_folder: true, permalink: "relative" });
    const f = zoho({ data: [meta, folder], links: { cursor: { has_next: false } } });
    const result = await zohoWorkdrive.list_folder(f.ctx, nested);
    expect(result.files).toMatchObject([
      { kind: "file", parent_id: "parent", mime_type: "text/plain", modified: "", size: null, web_link: "https://files.test/report", owned_by_me: null, owner: "" },
      { kind: "folder", size: null, owned_by_me: null, web_link: "" },
    ]);
    expect(result.more).toBeUndefined();
  });

  it("returns partial results when a team or result budget runs out", async () => {
    const teams = { data: [team, resource("teams", "second")] };
    for (const [budget, max] of [[2, 5], [10, 1]]) {
      const f = zoho(teams, page);
      f.ctx.callBudget = budget;
      const result = await zohoWorkdrive.search_files(f.ctx, { ...search, max_results: max });
      expect(result).toMatchObject({ more: true, files: [{ id: "doc" }] });
      expect(f.request).toHaveBeenCalledTimes(2);
    }
  });

  it("uses a single team result, ignores trashed records, and signals further pages or extra matches", async () => {
    const trashed = resource("files", "old", { status: "51" });
    const f = zoho({ data: team }, { data: [trashed, file()], links: { next: true } },
      { data: team }, { data: [file(), file("extra")] }, { data: team }, { data: Array(51).fill(file()) });
    expect(await zohoWorkdrive.search_files(f.ctx, search)).toMatchObject({ more: true, files: [{ id: "doc" }] });
    expect(await zohoWorkdrive.search_files(f.ctx, { ...search, max_results: 1 })).toMatchObject({ more: true, files: [{ id: "doc" }] });
    await expect(zohoWorkdrive.search_files(f.ctx, search)).rejects.toThrow("too many search results");
  });

  it("reports only recognised personal grants and interprets role 6 as read access on folders", async () => {
    const permissions = [6, 34, 2].map(role => resource("permissions", "p" + role, {
      email_id: role + "@example.test", role_id: role, shared_type: "personal", is_expired: "false",
    }));
    const f = zoho({ data: file("doc", "folder") }, { data: permissions });
    const result = await zohoWorkdrive.get_file(f.ctx, target);
    expect(result.file.sharing).toEqual([
      { type: "user", role: "reader", who: "6@example.test" },
      { type: "user", role: "reader", who: "34@example.test" },
    ]);
    expect(result.file.sharing_truncated).toBe(true);
  });

  it("refuses malformed or oversized file content even after valid metadata", async () => {
    const f = zoho(page, { bytes: "bad" }, page, { bytes: new ArrayBuffer(MAX_ATTACHMENT_BYTES + 1) });
    await expect(zohoWorkdrive.read_file(f.ctx, read)).rejects.toThrow("invalid file content");
    await expect(zohoWorkdrive.read_file(f.ctx, read)).rejects.toThrow("byte limit");
  });

  it("rejects a different file on metadata, rename, move and share without further requests", async () => {
    const wrong = { data: file("other") };
    const f = zoho(wrong, wrong, wrong, wrong);
    await expect(zohoWorkdrive.get_file(f.ctx, target)).rejects.toThrow("different file");
    await expect(zohoWorkdrive.rename_file(f.ctx, { ...target, name: "New" })).rejects.toThrow("different file");
    await expect(zohoWorkdrive.move_file(f.ctx, { ...target, folder_id: "new" })).rejects.toThrow("different file");
    await expect(zohoWorkdrive.share_file(f.ctx, share)).rejects.toThrow("different file");
    expect(f.request.mock.calls.map(args => args[1])).toEqual(["GET", "PATCH", "PATCH", "GET"]);
  });

  it("checks folder names before writes, and rejects error bodies and non-folder confirmations", async () => {
    const f = zoho({ error: "refused" }, { errors: [] }, page);
    const args = { account, parent_id: "parent", name: "Folder" };
    await expect(zohoWorkdrive.create_folder(f.ctx, { ...args, name: "x".repeat(201) })).rejects.toThrow("200 characters");
    expect(f.request).not.toHaveBeenCalled();
    for (let i = 0; i < 2; i++) await expect(zohoWorkdrive.create_folder(f.ctx, args)).rejects.toThrow("confirm the change");
    await expect(zohoWorkdrive.create_folder(f.ctx, args)).rejects.toThrow("confirm folder creation");
    expect(f.request).toHaveBeenCalledTimes(3);
  });

  it("discovers the private space before creating a folder or uploading into the root", async () => {
    const receipt = { data: [{ attributes: { resource_id: "doc" } }] };
    const f = zoho(...rootPages, { data: file("parent", "folder") }, ...rootPages, receipt, page);
    expect((await zohoWorkdrive.create_folder(f.ctx, { account, name: "parent" })).file.kind).toBe("folder");
    expect(f.request.mock.calls[3][3]).toMatchObject({ once: true, body: { data: { attributes: { parent_id: "space" } } } });
    expect((await zohoWorkdrive.upload_file(f.ctx, { ...upload, content: "YWJj", encoding: "base64" })).file.id).toBe("doc");
    const { multipart } = f.request.mock.calls[7][3] as { multipart: FormData };
    expect(multipart.get("parent_id")).toBe("space");
    expect(multipart.get("override-name-exist")).toBe("false");
    expect(f.request.mock.calls[8][2]).toBe("/files/doc");
  });

  it.each([file("other"), file("doc", "folder")])("requires an uploaded file with the confirmed ID and type %#", async data => {
    const f = zoho({ data: [{ attributes: { resource_id: "doc" } }] }, { data });
    await expect(zohoWorkdrive.upload_file(f.ctx, { ...upload, parent_id: "parent" })).rejects.toThrow("confirm the uploaded file");
    expect(f.request).toHaveBeenCalledTimes(2);
  });

  it.each([["file", "writer", 5], ["folder", "reader", 6]] as const)(
    "verifies the returned %s %s grant", async (kind, role, code) => {
      const f = zoho({ data: file("doc", kind) }, { data: resource("permissions", "p", { role_id: code, resource_id: "doc", email_id: recipient }) });
      expect(await zohoWorkdrive.share_file(f.ctx, { ...share, role })).toMatchObject({ role, shared_with: [recipient] });
      expect(f.request.mock.calls[1][3]).toMatchObject({ once: true, body: { data: { attributes: { role_id: String(code), send_notification_mail: false } } } });
    });

  it.each([{ email_id: "other@example.test" }, { role_id: 5 }, { resource_id: "other" }])(
    "requires the exact recipient, role and resource for a share receipt %#", async mismatch => {
      const attributes = { role_id: 34, email_id: recipient, resource_id: "doc", ...mismatch };
      const f = zoho(page, { data: resource("permissions", "p", attributes) });
      await expect(zohoWorkdrive.share_file(f.ctx, share)).rejects.toThrow("did not confirm the requested share");
    });

  it("stops after a partial share and counts confirmed permissions only", async () => {
    const f = zoho(page, { data: resource("permissions", "p", { role_id: 34, email_id: recipient, resource_id: "doc" }) }, new ZohoError(409, "conflict"));
    await expect(zohoWorkdrive.share_file(f.ctx, { ...share, with: [recipient, "second@example.test", "third@example.test"] }))
      .rejects.toThrow("stopped after 1 confirmed shares");
    expect(f.request).toHaveBeenCalledTimes(3);
  });
});
