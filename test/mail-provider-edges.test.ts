import { describe, expect, it, vi } from "vitest";
import { MAX_ATTACHMENT_BYTES, SCOPES, TOOL_BY_NAME, type ToolCtx } from "../src/tools";
import { PROVIDERS } from "../src/providers";
import { MS_SCOPES, normaliseScopes } from "../src/microsoft";
import { ZOHO_SCOPES, normaliseZohoScopes } from "../src/zoho";
import { ZohoError } from "../src/zoho-client";
import * as outlook from "../src/outlook-tools";
import * as zoho from "../src/zoho-tools";
import { FOLDER_IDS as ms } from "./fake-microsoft";
import { ZOHO_FOLDER_IDS as z } from "./fake-zoho";

const email = "reader@example.test";
const to = "friend@example.test";
const attachment = { message_id: "1001_8", attachment_id: "9", as_text: false };
const query = (query: string) => ({ query, max_results: 5, include_spam_trash: false });

// The normal provider fakes return valid pages. These stubs also model missing fields and failed follow-up calls.
function replies(...pages: unknown[]) {
  return vi.fn(async (..._args: unknown[]) => {
    if (!pages.length) throw new Error("Unexpected provider request");
    const page = pages.shift();
    if (page instanceof Error) throw page;
    return page;
  });
}

function zohoMail(...pages: unknown[]) {
  const request = replies(...pages);
  const ctx = { alias: "reader", email, provider: "zoho", zoho: { folders: z, request } } as unknown as ToolCtx;
  return { ctx, request };
}

function outlookMail(...pages: unknown[]) {
  const request = replies(...pages);
  const folders = vi.fn(async () => ms);
  const ctx = { alias: "reader", email, provider: "microsoft", graph: { folders, request } } as unknown as ToolCtx;
  return { ctx, request, folders };
}

function gmailCall(gmail: object, name: string, args: object) {
  const row = TOOL_BY_NAME.get(name)!;
  const ctx = { alias: "reader", email, provider: "google", gmail } as unknown as ToolCtx;
  return row.handler(ctx, row.input.parse({ account: ctx.alias, ...args }));
}

describe("Mail permission mapping", () => {
  it("distinguishes read, draft, send, label and settings grants across providers", () => {
    function allows(provider: keyof typeof PROVIDERS, grants: string[], name: string) {
      const p = PROVIDERS[provider];
      const tool = TOOL_BY_NAME.get(name)!;
      const scope = p.scopeFor(tool);
      return !!p.handlerFor(tool) && (!scope || p.hasScope(grants, scope));
    }
    expect(allows("google", [SCOPES.modify], "get_thread")).toBe(true);
    expect(allows("google", [SCOPES.read], "create_draft")).toBe(false);
    const graph = normaliseScopes("https://graph.microsoft.com/Mail.ReadWrite MailboxSettings.Read");
    expect(allows("microsoft", graph, "get_thread")).toBe(true);
    expect(allows("microsoft", graph, "send_draft")).toBe(false);
    expect(allows("microsoft", graph, "create_label")).toBe(false);
    expect(allows("microsoft", [MS_SCOPES.settingsWrite], "list_filters")).toBe(true);
    const grants = normaliseZohoScopes("ZohoMail.messages.ALL, ZohoMail.tags.READ");
    expect(allows("zoho", grants, "delete_draft")).toBe(true);
    expect(allows("zoho", grants, "create_label")).toBe(false);
    expect(allows("zoho", grants, "list_send_as")).toBe(false);
    expect(allows("zoho", [ZOHO_SCOPES.accounts], "list_send_as")).toBe(true);
  });
});

describe("Zoho Mail", () => {
  it("combines folder, phrase, attachment and date searches, then enforces exact boundaries and flags", async () => {
    const start = Date.UTC(2026, 2, 1);
    const first = { messageId: 5, folderId: z.inbox, threadId: 44, status: "0", flagid: "important", receivedTime: start };
    const { ctx, request } = zohoMail([
      first, { ...first, messageId: 6, subject: "Newest", receivedTime: start + 1 },
      { ...first, messageId: 7, folderId: z.sent }, { ...first, messageId: 8, status: "read" },
      { ...first, messageId: 9, flagid: "flag_not_set" }, { ...first, messageId: 10, receivedTime: start - 1 },
      { ...first, messageId: 11, receivedTime: start + 86400000 }, { ...first, messageId: "invalid" },
    ]);
    const result = await zoho.search(ctx, query('in:inbox subject:"weekly plan" has:attachment after:2026/3/1 before:2026/3/2 is:unread is:starred'));
    expect(request).toHaveBeenCalledWith("mail", "GET", "messages/search", { query: {
      searchKey: 'in:Inbox::subject:"weekly plan"::has:attachment::fromDate:28-Feb-2026::toDate:02-Mar-2026', limit: 200,
    } });
    expect(result.threads).toMatchObject([{ thread_id: "44", messages: 2, subject: "Newest", labels: ["INBOX", "UNREAD", "STARRED"] }]);
  });

  it("resolves label names and excludes trash by default, including sparse messages without a time", async () => {
    const { ctx, request } = zohoMail([{ labelId: 42, displayName: "Travel" }], [
      { messageId: 7, folderId: z.trash }, { messageId: 8, folderId: z.sent }, { messageId: 9, folderId: z.drafts },
    ]);
    const result = await zoho.search(ctx, query("label:travel is:read"));
    expect(request.mock.calls[1][3]).toMatchObject({ query: { labelid: "42", status: "read" } });
    expect(result.threads).toMatchObject([{ labels: ["SENT"], date: "" }, { labels: ["DRAFT"] }]);
  });

  it.each([
    ["red OR blue", /OR searches/], ["-red", /Excluding words/], ["label:Work word", /cannot be combined/],
    ["subject:one::two", /Not a search term/],
  ] as const)("refuses unsupported search %s before fetching", async (q, message) => {
    const { ctx, request } = zohoMail();
    await expect(zoho.search(ctx, query(q))).rejects.toThrow(message);
    expect(request).not.toHaveBeenCalled();
  });

  it("converts HTML to marked text, decodes escaped addresses and reports incomplete attachment metadata", async () => {
    const { ctx } = zohoMail([{ messageId: 7, folderId: z.trash, sentDateInGMT: 1000, hasAttachment: true,
      toAddress: "&quot;North, Lee&quot;&lt;lee@example.test&gt;", ccAddress: "Not Provided" }],
      { content: "<style>hidden</style><p>Tea &amp; coffee<br>Today</p>" }, { attachments: [{ attachmentId: 11 }] });
    const result = await zoho.getThread(ctx, { thread_id: "11", max_body_chars: 200 });
    expect(result.messages).toMatchObject([{ labels: ["TRASH"], to: "North, Lee <lee@example.test>", cc: "",
      date: "1970-01-01T00:00:01.000Z", attachments: [{ attachment_id: "11", size: 0 }] }]);
    expect(result.messages[0].body).toContain("Tea & coffee\nToday");
    expect(result.messages[0].body).not.toContain("hidden");
  });

  it("stops a moved-message lookup at its budget and propagates non-404 failures", async () => {
    const missing = zohoMail(new ZohoError(404, "Moved"));
    const args = { thread_id: "m1001_9", max_body_chars: 200 };
    await expect(zoho.getThread({ ...missing.ctx, callBudget: 1 }, args)).rejects.toThrow(/request limit/);
    expect(missing.request).toHaveBeenCalledTimes(1);
    const refused = zohoMail(new ZohoError(403, "Permission denied"));
    await expect(zoho.getThread(refused.ctx, args)).rejects.toThrow("Permission denied");
    expect(refused.request).toHaveBeenCalledTimes(1);
  });

  it("refuses missing and overlong conversations before reading content", async () => {
    await expect(zoho.getThread(zohoMail({}).ctx, { thread_id: "9", max_body_chars: 200 })).rejects.toThrow("Thread not found");
    const { ctx, request } = zohoMail(Array(101).fill({ messageId: "1", folderId: z.inbox }));
    await expect(zoho.getThread(ctx, { thread_id: "9", max_body_chars: 200 })).rejects.toThrow(/more than 100/);
    expect(request).toHaveBeenCalledTimes(1);
  });

  it.each([
    [{}, /Attachment not found/],
    [{ attachments: [{ attachmentId: 9 }] }, /how large/],
    [{ attachments: [{ attachmentId: 9, attachmentSize: MAX_ATTACHMENT_BYTES + 1 }] }, /byte limit/],
  ] as const)("does not download an unavailable or unbounded attachment %#", async (page, message) => {
    const { ctx, request } = zohoMail(page);
    await expect(zoho.getAttachment(ctx, attachment)).rejects.toThrow(message);
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("uses actual bytes for binary results and refuses a larger download than reported", async () => {
    const meta = { attachments: [{ attachmentId: 9, attachmentSize: "3" }] };
    const { ctx } = zohoMail(meta, { bytes: new Uint8Array([1, 2]).buffer }, meta, { bytes: new ArrayBuffer(MAX_ATTACHMENT_BYTES + 1) });
    await expect(zoho.getAttachment(ctx, attachment)).resolves.toMatchObject({ size: 2, encoding: "base64", data: "AQI=" });
    await expect(zoho.getAttachment(ctx, attachment)).rejects.toThrow(/byte limit/);
  });

  it("only changes messages eligible for each label operation", async () => {
    const thread = [{ messageId: 1, folderId: z.inbox, status: "read" }, { messageId: 2, folderId: z.archive, status: "unread", flagid: "important" }];
    const { ctx, request } = zohoMail([{ labelId: 74, displayName: "Old" }], thread, {}, {}, {}, {});
    await zoho.modifyLabels(ctx, { thread_id: "9", add: ["UNREAD", "STARRED"], remove: ["old", "INBOX"] });
    expect(request.mock.calls.slice(2).map(call => call[3])).toMatchObject([
      { body: { mode: "removeLabel", labelId: ["74"], messageId: ["1", "2"] } },
      { body: { mode: "markAsUnread", messageId: ["1"] } },
      { body: { mode: "setFlag", flagid: "important", messageId: ["1"] } },
      { body: { mode: "archiveMails", messageId: ["1"] } },
    ]);
    const restore = zohoMail(thread, {}, {}, {});
    await zoho.modifyLabels(restore.ctx, { thread_id: "9", add: ["INBOX"], remove: ["UNREAD", "STARRED"] });
    expect(restore.request.mock.calls.slice(1).map(call => call[3])).toMatchObject([
      { body: { mode: "markAsRead", messageId: ["2"] } },
      { body: { mode: "setFlag", flagid: "flag_not_set", messageId: ["2"] } },
      { body: { mode: "unArchiveMails", messageId: ["1", "2"] } },
    ]);
  });

  it("keeps the existing draft if an attachment cannot be carried or the new draft lacks an id", async () => {
    const args = { draft_id: "1002_5", body: "Revised" };
    const large = zohoMail({ hasAttachment: true }, {}, { attachments: [{ attachmentName: "report", attachmentSize: MAX_ATTACHMENT_BYTES + 1 }] });
    await expect(zoho.updateDraft(large.ctx, args)).rejects.toThrow(/cannot carry over/);
    expect(large.request.mock.calls.every(c => c[1] === "GET")).toBe(true);
    const missing = zohoMail({ toAddress: to }, {}, {}, {});
    await expect(zoho.updateDraft(missing.ctx, args)).rejects.toThrow(/did not return an id/);
    // The third read asks for inline images, which hasAttachment does not count.
    expect(missing.request.mock.calls.map(c => c[1])).toEqual(["GET", "GET", "GET", "POST"]);
  });

  it("preserves reply headers and Bcc, reporting both copies if old draft removal fails", async () => {
    const { ctx, request } = zohoMail({ threadId: 55, toAddress: to }, { headerContent: {
      "in-reply-to": ["<msg@example.test>"], References: "<ref@example.test>", Bcc: ["copy@example.test"],
    } }, {}, { messageId: 6 }, new ZohoError(403, "Cannot remove draft"));
    const result = await zoho.updateDraft(ctx, { draft_id: "1002_5", body: "New" });
    expect(request.mock.calls[3][3]).toMatchObject({ body: { toAddress: to, bccAddress: "copy@example.test", inReplyTo: "<msg@example.test>",
      refHeader: "<ref@example.test>", mode: "draft" } });
    expect(result).toMatchObject({ draft_id: "1002_6", thread_id: "55", note: expect.stringContaining("still in Drafts") });
  });

  it("does not return malformed send-as records", async () => {
    await expect(zoho.listSendAs(zohoMail({}).ctx)).rejects.toThrow(/did not return send-as/);
    await expect(zoho.listSendAs(zohoMail({ sendMailDetails: [{ fromAddress: " " }] }).ctx)).rejects.toThrow(/invalid send-as/);
  });
});

describe("Outlook mail", () => {
  it.each(["after:bad", "since:2026-02-29", "before:2026-13-01", "older_than:101y"])("rejects invalid dates in %s", q => {
    expect(() => outlook.parseQuery(q)).toThrow(/Not a date/);
  });

  it("applies date, flag, state and category filters to mixed relevance results", async () => {
    const hit = { id: "m", isRead: true, flag: { flagStatus: "flagged" }, categories: ["Trip"], receivedDateTime: "2024-02-29T00:00:00Z", parentFolderId: ms.sentitems };
    const { ctx, request } = outlookMail({ value: [hit, { ...hit, id: "2", isRead: false }, { ...hit, id: "3", flag: {} },
      { ...hit, id: "4", receivedDateTime: "2024-03-01T00:00:00Z" }, { ...hit, id: "5", receivedDateTime: undefined }, { ...hit, id: "6", categories: undefined }] });
    const result = await outlook.search(ctx, query("has:attachment is:read is:starred after:2024-02-29 before:2024-03-01 label:trip"));
    expect(request.mock.calls[0][2]).toMatchObject({ query: { $search: '"hasAttachments:true AND received>=2024-02-28 AND received<2024-03-02"', $top: 50 } });
    expect(result.threads).toMatchObject([{ thread_id: "m", labels: ["SENT", "STARRED", "Trip"], subject: "", snippet: "" }]);
  });

  it("keeps a next-page indication from a secondary folder and counts duplicates only once", async () => {
    const { ctx } = outlookMail({}, { value: [{ id: "one" }], "@odata.nextLink": "more" }, { value: [{ id: "one" }, { id: "two" }] });
    const result = await outlook.search(ctx, { ...query("in:anywhere hello"), detail: "compact" });
    expect(result.more).toBe(true);
    expect(result.threads).toMatchObject([{ thread_id: "one", messages: 1, date: "" }, { thread_id: "two", messages: 1 }]);
    expect(result.threads[0]).not.toHaveProperty("labels");
  });

  it("uses the folder and UTC half-open date range for a non-text search", async () => {
    const { ctx, request } = outlookMail({});
    await outlook.search(ctx, query("in:sent since:2026/1/1 before:2026/1/2"));
    expect(request.mock.calls[0]).toMatchObject(["GET", "mailFolders/sentitems/messages", {
      query: { $filter: "receivedDateTime ge 2026-01-01T00:00:00Z and receivedDateTime lt 2026-01-02T00:00:00Z" },
    }]);
  });

  it("handles sparse drafts and omits inline attachments while preserving missing metadata defaults", async () => {
    const { ctx } = outlookMail({ value: [{ id: "draft", isDraft: true, hasAttachments: true }] },
      { value: [{ id: "embedded", isInline: true }, { id: "visible" }] });
    const result = await outlook.getThread(ctx, { thread_id: "7", max_body_chars: 200 });
    expect(result.messages).toMatchObject([{ labels: ["DRAFT"], date: "", subject: "", rfc_message_id: "", to: "", cc: "",
      attachments: [{ attachment_id: "visible", filename: "", mime_type: "", size: 0 }] }]);
  });

  it("requires a declared size and file attachment type before returning binary data", async () => {
    const { ctx, request } = outlookMail({}, { size: 2 }, { "@odata.type": "#microsoft.graph.itemAttachment" },
      { size: 2 }, { "@odata.type": "#microsoft.graph.fileAttachment", contentBytes: "AQI=" });
    await expect(outlook.getAttachment(ctx, attachment)).rejects.toThrow(/how large/);
    expect(request).toHaveBeenCalledTimes(1);
    await expect(outlook.getAttachment(ctx, attachment)).rejects.toThrow(/Only file attachments/);
    await expect(outlook.getAttachment(ctx, attachment)).resolves.toMatchObject({ encoding: "base64", data: "AQI=", size: 2 });
  });

  it("retains note-to-self recipients and escapes plain quoted text when adding HTML", async () => {
    const self = { emailAddress: { address: email } };
    const { ctx, request } = outlookMail({ value: [{ id: "1", from: self, toRecipients: [self] }] },
      { id: "reply", body: { contentType: "text", content: "A & B < C" }, toRecipients: [self, {}] }, {});
    const result = await outlook.replyDraft(ctx, { thread_id: "7", reply_all: false, body: "Hello", html_body: "<p>Hello</p>" });
    expect(request.mock.calls[2]).toEqual(["PATCH", "messages/reply", { body: { body: {
      contentType: "html", content: "<p>Hello</p><pre>A &amp; B &lt; C</pre>",
    }, toRecipients: [self], ccRecipients: [] } }]);
    expect(result).toMatchObject({ to: [email], cc: [], thread_id: "7" });
  });

  it("refuses incomplete inbox rules without posting and maps the supported conditions", async () => {
    const { ctx, folders, request } = outlookMail({ id: "rule" });
    const rule = { archive: false, mark_read: false };
    await expect(outlook.createFilter(ctx, rule)).rejects.toThrow(/at least one of from/);
    await expect(outlook.createFilter(ctx, { ...rule, to })).rejects.toThrow(/at least one of add_label/);
    folders.mockResolvedValueOnce({});
    await expect(outlook.createFilter(ctx, { ...rule, to, archive: true })).rejects.toThrow(/no Archive/);
    expect(request).not.toHaveBeenCalled();
    await outlook.createFilter(ctx, { ...rule, to, subject: "Trip", query: "ticket", mark_read: true });
    expect(request.mock.calls[0][2]).toMatchObject({ body: { actions: { markAsRead: true }, conditions: {
      sentToAddresses: [{ emailAddress: { address: to } }], subjectContains: ["Trip"], bodyOrSubjectContains: ["ticket"],
    } } });
  });

  it("leaves unchanged messages alone and clears the flag only for flagged messages", async () => {
    const { ctx, request } = outlookMail({ value: [{ id: "1" }, { id: "2", flag: { flagStatus: "flagged" } }] }, {});
    await outlook.star(ctx, { thread_id: "9", starred: false });
    expect(request.mock.calls.slice(1)).toEqual([["PATCH", "messages/2", { body: { flag: { flagStatus: "notFlagged" } } }]]);
  });
});

describe("Gmail summaries, MIME and changes", () => {
  it("rejects malformed or oversized search pages before requesting summaries", async () => {
    const google = { searchThreads: replies({ threads: {} }, { threads: [{ id: "1" }, { id: "2" }] }), getSearchThreads: replies() };
    for (let i = 0; i < 2; i++) {
      await expect(gmailCall(google, "search", { query: "trip", max_results: 1 })).rejects.toThrow(/invalid search page/);
    }
    expect(google.getSearchThreads).not.toHaveBeenCalled();
  });

  it("handles a missing summary without discarding pagination or other threads", async () => {
    const google = { searchThreads: replies({ threads: [{ id: "1" }, { id: "2" }], nextPageToken: "next" }),
      getSearchThreads: replies([{}, { messages: [{ id: "3" }] }]) };
    await expect(gmailCall(google, "search", { query: "work" })).resolves.toMatchObject({
      more: true, threads: [{ thread_id: "1", subject: "", from: "", date: "", labels: [], messages: 0 }, { thread_id: "2", messages: 1, snippet: "" }],
    });
  });

  it("reads the first HTML body only when plain text is absent and ignores attachment content", async () => {
    const html = { mimeType: "text/html", body: { data: btoa("<p>Lunch &amp; tea<br>Today</p>") } };
    const text = { mimeType: "text/plain", body: { data: btoa("Alternative") } };
    const google = { getThread: replies({ messages: [
      { id: "1", payload: { parts: [html, { ...text, filename: "note.txt" }, { filename: "other", body: { attachmentId: "4" } }] } },
      { id: "2", payload: { parts: [html, { parts: [text] }] } }, { id: "3" },
    ] }) };
    await expect(gmailCall(google, "get_thread", { thread_id: "t" })).resolves.toMatchObject({ messages: [
      { body: expect.stringContaining("Lunch & tea\nToday"), attachments: [{ attachment_id: "4", filename: "other", mime_type: "", size: 0 }] },
      { body: expect.stringContaining("Alternative") }, { labels: [], subject: "", attachments: [] },
    ] });
  });

  it("checks decoded size even when the server reports a smaller attachment", async () => {
    const google = { getAttachment: replies({ size: 1, data: btoa("a".repeat(MAX_ATTACHMENT_BYTES + 1)) }) };
    await expect(gmailCall(google, "get_attachment", attachment)).rejects.toThrow(/byte limit/);
  });

  it("resolves mixed label ids and names while refusing unknown labels before mutation", async () => {
    const google = { listLabels: replies({ labels: [{ id: "ID", name: "Trip" }] }, {}), modifyThread: replies({}) };
    await gmailCall(google, "modify_labels", { thread_id: "7", add: ["STARRED", "trip"], remove: ["UNREAD"] });
    expect(google.modifyThread).toHaveBeenCalledWith("7", ["STARRED", "ID"], ["UNREAD"]);
    await expect(gmailCall(google, "modify_labels", { thread_id: "7", add: ["Missing"] })).rejects.toThrow(/Unknown label/);
    expect(google.modifyThread).toHaveBeenCalledTimes(1);
  });

  it("refuses missing drafts and draft-only conversations without writing a message", async () => {
    const google = { getDraft: replies({}), getThread: replies({ messages: [{ id: "1", labelIds: ["DRAFT"] }] }), createDraft: replies(), updateDraft: replies() };
    await expect(gmailCall(google, "update_draft", { draft_id: "1", body: "Hello" })).rejects.toThrow(/Draft not found/);
    await expect(gmailCall(google, "reply_draft", { thread_id: "2", body: "Hello" })).rejects.toThrow(/no messages/);
    expect(google.createDraft).not.toHaveBeenCalled();
    expect(google.updateDraft).not.toHaveBeenCalled();
  });
});
