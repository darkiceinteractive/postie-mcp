import { afterEach, describe, expect, it, vi } from "vitest";
import { fakeOrigin } from "../src/demo-origins";
import type { Env } from "../src/env";
import { GmailClient, type TokenCache } from "../src/gmail";
import { GraphClient } from "../src/graph";
import * as outlook from "../src/outlook-tools";
import { MAX_ATTACHMENT_BYTES, TOOL_BY_NAME, type ToolCtx } from "../src/tools";
import { SEND_UNCONFIRMED, ZohoClient } from "../src/zoho-client";
import * as zoho from "../src/zoho-tools";
import { rawOf } from "./fake-google";
import { FOLDER_IDS } from "./fake-microsoft";
import { ZOHO_FOLDER_IDS as folders } from "./fake-zoho";

const email = "owner@example.test", to = "team@example.test", copy = "copy@example.test";
const env = { DEMO_MODE: "1", GMAIL_API_BASE: fakeOrigin + "/gmail", GRAPH_API_BASE: fakeOrigin, ZOHO_MAIL_BASE: fakeOrigin } as Env;
const tokens = { get: async () => ({ token: "" }) } as unknown as TokenCache;

// Exercise the normal transport and response handling, with no network fallback.
function fixture(...responses: (Response | Error)[]) {
  const requests: Request[] = [];
  vi.stubGlobal("fetch", async (input: RequestInfo | URL, init: RequestInit) => {
    requests.push(new Request(input, init));
    const result = responses.shift();
    if (!result) throw new Error("Unexpected provider request");
    if (result instanceof Error) throw result;
    return result;
  });
  const z = new ZohoClient(env, tokens, { accountId: "42", dc: "au", folders });
  const { inbox, archive, junkemail, deleteditems, sentitems, drafts } = FOLDER_IDS;
  const graph = new GraphClient(env, tokens, { value: { inbox, archive, junkemail, deleteditems, sentitems, drafts } });
  const gmail = new GmailClient(env, tokens);
  const ctx = { alias: "owner", email, gmail, graph, zoho: z } as unknown as ToolCtx;
  function google(name: string, args: object) {
    const row = TOOL_BY_NAME.get(name)!;
    return row.handler(ctx, row.input.parse({ account: ctx.alias, ...args }));
  }
  const paths = () => requests.map(r => r.method + " " + new URL(r.url).pathname);
  return { ctx, z, gmail, google, requests, paths };
}

afterEach(() => vi.unstubAllGlobals());

describe("Zoho Mail confirmation and draft recovery", () => {
  const data = (value: unknown) => Response.json({ data: value });
  const draft = { draft_id: folders.drafts + "_14" };
  const details = { toAddress: to, subject: "June", threadId: "91" };
  const header = { headerContent: { Bcc: [copy], "In-Reply-To": "<original@example.test>" } };
  const content = { content: "<p>Notes</p>" };
  const attachment = { attachmentId: "8", attachmentSize: 3, attachmentName: "notes.txt" };
  const attached = () => [data({ ...details, hasAttachment: "1" }), data(header), data(content), data({ attachments: [attachment] })];

  it("distinguishes a confirmed send from failed cleanup and preserves reply fields and the attachment", async () => {
    const { ctx, requests, paths } = fixture(data({ ...details, ccAddress: "other@example.test", hasAttachment: true }),
      data(header), data(content), data({ attachments: [attachment] }), new Response("abc"),
      data([{ storeName: "file", attachmentPath: "/uploads/8" }]), data({ messageId: 51 }), new Response(null, { status: 403 }));
    const result = await zoho.sendDraft(ctx, draft);
    expect(result).toMatchObject({ sent: true, message_id: folders.sent + "_51", thread_id: "91", draft_deleted: false,
      note: expect.stringContaining("still in Drafts") });
    expect(paths().slice(6)).toEqual(["POST /api/accounts/42/messages", "DELETE /api/accounts/42/folders/1002/messages/14"]);
    expect(await requests[6].json()).toMatchObject({
      fromAddress: email, toAddress: to, ccAddress: "other@example.test", bccAddress: copy,
      content: content.content, mailFormat: "html", inReplyTo: "<original@example.test>",
      attachments: [{ storeName: "file", attachmentPath: "/uploads/8", attachmentName: "notes.txt" }],
    });
  });

  it.each(["connection lost", "incomplete JSON", "empty acknowledgement"])(
    "reports an unconfirmed send after %s without retrying or deleting the draft", async outcome => {
      const response = outcome === "connection lost" ? new Error("Connection lost")
        : outcome === "incomplete JSON" ? new Response("{") : new Response(null, { status: 204 });
      const { ctx, paths } = fixture(data(details), data({}), data(content), response);
      await expect(zoho.sendDraft(ctx, draft)).rejects.toThrow(SEND_UNCONFIRMED);
      expect(paths().slice(3)).toEqual(["POST /api/accounts/42/messages"]);
    });

  it("requires a recipient and a draft folder before sending", async () => {
    const { ctx, requests } = fixture(data({ toAddress: "", ccAddress: "Not Provided" }), data({}), data(content));
    await expect(zoho.sendDraft(ctx, { draft_id: folders.inbox + "_14" })).rejects.toThrow(/Draft not found/);
    expect(requests).toHaveLength(0);
    await expect(zoho.sendDraft(ctx, draft)).rejects.toThrow(/no recipients/);
    expect(requests.map(r => r.method)).toEqual(["GET", "GET", "GET"]);
  });

  it("retains the provider error when draft retrieval fails before sending", async () => {
    const { ctx, requests } = fixture(new Response(null, { status: 503 }));
    await expect(zoho.sendDraft(ctx, draft)).rejects.toMatchObject({ status: 503, message: "Zoho Mail 503" });
    expect(requests.map(r => r.method)).toEqual(["GET"]);
  });

  it("refuses to send when attachment bytes exceed the declared size and the carry limit", async () => {
    const { ctx, requests } = fixture(...attached(), new Response(new Uint8Array(MAX_ATTACHMENT_BYTES + 1)));
    await expect(zoho.sendDraft(ctx, draft)).rejects.toThrow(/Finish it in Zoho Mail/);
    expect(requests).toHaveLength(5);
    expect(requests.every(r => r.method === "GET")).toBe(true);
  });

  it("does not send an incomplete attachment upload or delete the source draft", async () => {
    const { ctx, paths } = fixture(...attached(), new Response("abc"), data({ storeName: "file" }));
    await expect(zoho.sendDraft(ctx, draft)).rejects.toThrow(/did not accept an attachment upload/);
    expect(paths().slice(5)).toEqual(["POST /api/accounts/42/messages/attachments"]);
  });

  it("forwards a small attachment and names the skipped file without duplicating the subject prefix", async () => {
    const { ctx, requests } = fixture(data({ ...details, hasAttachment: true, subject: "Fw: June" }), data(content),
      data({ attachments: [attachment, { attachmentName: "large.zip", attachmentSize: MAX_ATTACHMENT_BYTES + 1 }] }),
      new Response("abc"), data({ storeName: "file", attachmentPath: "/uploads/8" }), data({ messageId: "52" }));
    const result = await zoho.forwardDraft(ctx, { message_id: folders.inbox + "_14", body: "", to: [to] });
    expect(result).toMatchObject({ draft_id: folders.drafts + "_52", skipped_attachments: ["large.zip"] });
    expect(await requests[5].json()).toMatchObject({ mode: "draft", subject: "Fw: June",
      attachments: [{ attachmentName: "notes.txt" }], content: expect.stringContaining("Forwarded message") });
  });

  it("keeps the source sender and attachment on a replacement draft", async () => {
    const { ctx, requests } = fixture(data({ ...details, fromAddress: "alias@example.test", hasAttachment: true }), data(header),
      data({ attachments: [attachment] }), new Response("abc"), data({ storeName: "file", attachmentPath: "/uploads/8" }),
      data({ messageId: "53" }), data({}));
    const result = await zoho.updateDraft(ctx, { ...draft, body: "New text", html_body: "<p>New text</p>" });
    expect(result).toMatchObject({ draft_id: folders.drafts + "_53", thread_id: "91" });
    expect(await requests[5].json()).toMatchObject({ mode: "draft", fromAddress: "alias@example.test", bccAddress: copy,
      attachments: [{ attachmentName: "notes.txt" }], mailFormat: "html", content: "<p>New text</p>" });
    expect(requests[6].method).toBe("DELETE");
  });

  it("honours Reply-To and removes duplicate, primary and self addresses on reply all", async () => {
    const { ctx, requests } = fixture(data([{ messageId: "8", folderId: folders.inbox, fromAddress: "sender@example.test",
      toAddress: [email, copy].join(","), ccAddress: [to, copy].join(",") }]), data({ headerContent: { "Reply-To": [to] } }), data({ messageId: 54 }));
    const result = await zoho.replyDraft(ctx, { thread_id: "91", body: "Yes", html_body: "<p>Yes</p>", reply_all: true });
    expect(result).toMatchObject({ to: [to], cc: [copy] });
    expect(new URL(requests[1].url).pathname).toMatch(/\/messages\/8\/header$/);
    expect(await requests[2].json()).toMatchObject({ action: "replyall", mode: "draft", mailFormat: "html", toAddress: to, ccAddress: copy });
  });

  it("refuses a reply to a sent message with no usable recipients", async () => {
    const { ctx, requests } = fixture(data([{ messageId: "8", folderId: folders.sent, fromAddress: email }]));
    await expect(zoho.replyDraft(ctx, { thread_id: "91", body: "Yes", reply_all: true })).rejects.toThrow(/went only to Bcc addresses/);
    expect(requests.map((r) => r.method)).toEqual(["GET", "GET"]);
  });

  it("marks a full last scan page incomplete while skipping malformed entries", async () => {
    const items = Array.from({ length: 100 }, (_, i) => ({ messageId: i === 0 ? "missing" : String(i), folderId: folders.sent, receivedTime: 1000 }));
    const { z, requests } = fixture(data(items));
    const charge = vi.fn();
    const result = await zoho.recentMail(z, "sent", 1, 1, charge);
    expect(result.complete).toBe(false);
    expect(result.items).toHaveLength(99);
    expect(charge).toHaveBeenCalledTimes(1);
    expect(new URL(requests[0].url).searchParams.get("folderId")).toBe(folders.sent);
  });
});

describe("Outlook mail provider responses", () => {
  const draft = { draft_id: "d1" };
  const current = { id: "d1", isDraft: true, conversationId: "thread" };
  const address = (address: string) => ({ emailAddress: { address } });

  it("passes through a refused draft read without calling send", async () => {
    const { ctx, paths } = fixture(Response.json({ error: { message: "Mailbox unavailable" } }, { status: 403 }));
    await expect(outlook.sendDraft(ctx, draft)).rejects.toMatchObject({ status: 403, message: "Mailbox unavailable" });
    expect(paths()).toEqual(["GET /v1.0/me/messages/d1"]);
  });

  it("does not retry a send when Graph reports an unavailable service", async () => {
    const { ctx, paths } = fixture(Response.json(current), new Response("Unavailable", { status: 503 }));
    await expect(outlook.sendDraft(ctx, draft)).rejects.toMatchObject({ status: 503 });
    expect(paths()).toEqual(["GET /v1.0/me/messages/d1", "POST /v1.0/me/messages/d1/send"]);
  });

  it("keeps the original IDs after an empty update response and omits sender changes", async () => {
    const { ctx, requests } = fixture(Response.json(current), new Response(null, { status: 204 }));
    const result = await outlook.updateDraft(ctx, { ...draft, body: "Revised", cc: [], bcc: [copy], from: "other@example.test" });
    expect(result).toMatchObject({ draft_id: draft.draft_id, thread_id: current.conversationId });
    expect(await requests[1].json()).toEqual({ body: { contentType: "text", content: "Revised" }, ccRecipients: [], bccRecipients: [address(copy)] });
  });

  it("honours an explicit sender and copy fields on a new draft", async () => {
    const { ctx, requests } = fixture(Response.json(current));
    await outlook.createDraft(ctx, { from: email, to: [to], cc: [copy], bcc: [], subject: "Notes", body: "Review" });
    expect(await requests[0].json()).toMatchObject({ from: address(email), toRecipients: [address(to)], ccRecipients: [address(copy)], bccRecipients: [] });
  });

  it("rejects an incomplete address before a new draft is posted", async () => {
    const { ctx, requests } = fixture();
    await expect(outlook.createDraft(ctx, { to: ["unknown"], subject: "Notes", body: "Review" })).rejects.toThrow(/invalid address/);
    expect(requests).toHaveLength(0);
  });

  it("keeps non-self copies and the new HTML when a reply comes back without a quoted body", async () => {
    const { ctx, requests } = fixture(Response.json({ value: [{ id: "original", from: address(to), toRecipients: [address(email)], ccRecipients: [address(email), address(copy)] }] }),
      Response.json({ id: "answer", toRecipients: [address(email)], ccRecipients: [address(email), address(copy)] }), Response.json({}));
    const result = await outlook.replyDraft(ctx, { thread_id: "thread", body: "Yes", html_body: "<p>Yes</p>", reply_all: true });
    expect(result).toMatchObject({ to: [to], cc: [copy], thread_id: "thread" });
    expect(await requests[2].json()).toEqual({ body: { contentType: "html", content: "<p>Yes</p>" }, toRecipients: [address(to)], ccRecipients: [address(copy)] });
  });

  it("checks actual downloaded attachment bytes even when the file reports a small size", async () => {
    const { ctx } = fixture(Response.json({ size: 1 }), Response.json({
      "@odata.type": "#microsoft.graph.fileAttachment", contentBytes: btoa("a".repeat(MAX_ATTACHMENT_BYTES + 1)),
    }));
    await expect(outlook.getAttachment(ctx, { message_id: "m1", attachment_id: "a1", as_text: false })).rejects.toThrow(/byte limit/);
  });

  it("clips a thread body while keeping an empty attachment listing", async () => {
    const { ctx } = fixture(Response.json({ value: [{ id: "m1", body: { content: "a".repeat(200) + "end" }, hasAttachments: true }] }), Response.json({}));
    const result = await outlook.getThread(ctx, { thread_id: "thread", max_body_chars: 200 });
    expect(result.messages[0]).toMatchObject({ body: expect.stringContaining("[truncated, 203 chars total]"), attachments: [] });
    expect(result.messages[0].body).not.toContain("aaaend");
  });

  it("changes only affected categories and flags without duplicating existing labels", async () => {
    const { ctx, requests, paths } = fixture(Response.json({ value: [{ displayName: "Review" }] }),
      Response.json({ value: [{ id: "old", categories: ["review"], isRead: false },
        { id: "new", isRead: true, flag: { flagStatus: "flagged" } }] }), Response.json({}));
    await outlook.modifyLabels(ctx, { thread_id: "thread", add: ["UNREAD", "review"], remove: ["STARRED"] });
    expect(paths().slice(2)).toEqual(["PATCH /v1.0/me/messages/new"]);
    expect(await requests[2].json()).toEqual({ categories: ["Review"], isRead: false, flag: { flagStatus: "notFlagged" } });
  });

  it.each([
    { add: ["INBOX"], remove: [], source: "archive", destination: "inbox" },
    { add: [], remove: ["INBOX"], source: "inbox", destination: "archive" },
  ])("limits an Inbox change to messages in $source", async ({ add, remove, source, destination }) => {
    const { ctx, requests, paths } = fixture(Response.json({ value: [{ id: "old" }, { id: "new" }] }),
      Response.json({ value: [{ id: "new" }] }), Response.json({}));
    await outlook.modifyLabels(ctx, { thread_id: "thread", add, remove });
    expect(paths().slice(1)).toEqual(["GET /v1.0/me/mailFolders/" + source + "/messages", "POST /v1.0/me/messages/new/move"]);
    expect(await requests[2].json()).toEqual({ destinationId: destination });
  });

  it("declines folder-only labels before touching either provider", async () => {
    const { ctx, requests } = fixture();
    const args = { thread_id: "91", add: ["DRAFT"], remove: [] };
    await expect(outlook.modifyLabels(ctx, args)).rejects.toThrow(/cannot be set as a label/);
    await expect(zoho.modifyLabels(ctx, args)).rejects.toThrow(/cannot be set as a label/);
    expect(requests).toHaveLength(0);
  });
});

describe("Gmail search, replies and provider errors", () => {
  function batch(...parts: { status?: number; data: unknown }[]) {
    const rows = parts.map(({ status = 200, data }, i) => [
      "--parts", "Content-Type: application/http", "Content-ID: <response-" + i + ">", "",
      "HTTP/1.1 " + status, "Content-Type: application/json", "", JSON.stringify(data), "",
    ].join("\r\n"));
    return new Response(rows.join("") + "--parts--\r\n", { headers: { "content-type": "multipart/mixed; boundary=parts" } });
  }

  it("retrieves a final singleton as metadata in the right order, even without its snippet", async () => {
    const threads = Array.from({ length: 6 }, (_, i) => ({ id: "t" + i }));
    const first = threads.slice(0, 5).map(({ id }) => ({ data: { messages: [{ id, snippet: id }] } }));
    const { google, requests, paths } = fixture(Response.json({ threads }), batch(...first), Response.json({ messages: [{ id: "last" }] }));
    const result = await google("search", { query: "June", detail: "compact" });
    expect(result).toMatchObject({ threads: threads.map(({ id }, i) => ({ thread_id: id, snippet: i === 5 ? "" : id })) });
    expect(paths().slice(1)).toEqual(["POST /gmail/batch/gmail/v1", "GET /gmail/gmail/v1/users/me/threads/t5"]);
    expect(new URL(requests[2].url).searchParams.get("format")).toBe("metadata");
  });

  it("declines an otherwise successful batch with a malformed summary", async () => {
    const { gmail, requests } = fixture(batch({ data: { messages: [] } }, { data: { messages: {} } }));
    await expect(gmail.getSearchThreads(["a", "b"])).rejects.toThrow(/invalid thread summary/);
    expect(requests).toHaveLength(1);
  });

  it("uses the failing part's status when a batch error lacks a message", async () => {
    const { gmail } = fixture(batch({ data: { messages: [] } }, { status: 410, data: {} }));
    await expect(gmail.getSearchThreads(["a", "b"])).rejects.toMatchObject({ status: 410, message: "Gmail API 410" });
  });

  it("keeps the HTTP status on a non-JSON batch error", async () => {
    const { gmail } = fixture(new Response("Unavailable", { status: 503 }));
    await expect(gmail.getSearchThreads(["a", "b"])).rejects.toMatchObject({ status: 503, message: "Gmail API 503" });
  });

  it("reports a non-JSON send error without repeating the request", async () => {
    const { google, paths, requests } = fixture(new Response("Unavailable", { status: 503 }));
    await expect(google("send_draft", { draft_id: "d1" })).rejects.toMatchObject({ status: 503, message: "The mail may have been sent. Check Sent before trying again." });
    expect(paths()).toEqual(["POST /gmail/gmail/v1/users/me/drafts/send"]);
    expect(await requests[0].json()).toEqual({ id: "d1" });
  });

  it("replies to the recipients of the owner's last message and retains the thread without reply headers", async () => {
    const headers = [
      { name: "From", value: email }, { name: "To", value: to }, { name: "Subject", value: "Re: June" },
      { name: "Cc", value: [email, to, copy].join(", ") },
    ];
    const { google, requests } = fixture(Response.json({ messages: [{ payload: { headers } }] }), Response.json({ id: "d1" }));
    const result = await google("reply_draft", { thread_id: "t1", body: "Review", reply_all: true });
    expect(result).toMatchObject({ draft_id: "d1", thread_id: "t1", to: [to], cc: [copy] });
    const body = await requests[1].json();
    expect(body).toMatchObject({ message: { threadId: "t1" } });
    const mime = rawOf({ body });
    expect(mime).toContain("Subject: Re: June\r\n");
    expect(mime).not.toMatch(/^(In-Reply-To|References):/m);
  });

  it("does not duplicate a forward prefix or add a blank introductory comment", async () => {
    const headers = [{ name: "Subject", value: "Fwd: June" }];
    const { google, requests } = fixture(Response.json({ payload: { headers } }), Response.json({ id: "d1" }));
    await google("forward_draft", { message_id: "m1", to: [to] });
    const mime = rawOf({ body: await requests[1].json() });
    expect(mime).toContain("Subject: Fwd: June\r\n");
    expect(atob(mime.split("\r\n\r\n")[1])).toMatch(/^---------- Forwarded message/);
  });

  it("handles an empty search and an empty labels listing without extra lookups", async () => {
    const { google, requests } = fixture(Response.json({}), Response.json({}));
    expect(await google("search", { query: "June" })).toMatchObject({ threads: [] });
    expect(await google("list_labels", {})).toMatchObject({ labels: [] });
    expect(requests).toHaveLength(2);
  });

  it("limits the first plain text body even if other MIME alternatives are available", async () => {
    const part = (text: string) => ({ mimeType: "text/plain", body: { data: btoa(text) } });
    const { google } = fixture(Response.json({ messages: [{ id: "m1", payload: { mimeType: "multipart/alternative", parts: [part("a".repeat(203)), part("other")] } }] }));
    expect(await google("get_thread", { thread_id: "t1", max_body_chars: 200 })).toMatchObject({
      messages: [{ body: expect.stringContaining("a".repeat(200) + "\n[truncated, 203 chars total]") }],
    });
  });

  it("requires filter criteria before looking up the label, then posts only the requested actions", async () => {
    const { google, requests } = fixture(Response.json({ labels: [{ id: "l1", name: "June" }] }), Response.json({ id: "f1" }));
    await expect(google("create_filter", { add_label: "June" })).rejects.toThrow(/at least one of from/);
    expect(requests).toHaveLength(0);
    await google("create_filter", { subject: "Notes", add_label: "June", mark_read: true });
    expect(await requests[1].json()).toEqual({ criteria: { subject: "Notes" }, action: { addLabelIds: ["l1"], removeLabelIds: ["UNREAD"] } });
  });
});
