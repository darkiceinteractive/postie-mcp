import { afterEach, describe, expect, it, vi } from "vitest";
import type { Env } from "../src/env";
import { GmailClient, TokenCache } from "../src/gmail";
import { GraphClient } from "../src/graph";
import { TOOL_BY_NAME, type ToolCtx } from "../src/tools";
import { gmailMessage } from "./fake-google";
import { FOLDER_IDS, msMessage } from "./fake-microsoft";

const env = { GMAIL_API_BASE: "https://google.example.test", GRAPH_API_BASE: "https://graph.example.test" } as Env;
const email = "mailbox@example.test";
const search = TOOL_BY_NAME.get("search")!;
afterEach(() => { vi.unstubAllGlobals(); });

function fixture(provider: ToolCtx["provider"], replies: Response[], events: string[] = [], retry = true) {
  const urls: URL[] = [];
  vi.stubGlobal("fetch", async (url: URL) => {
    urls.push(url);
    events.push("request");
    const next = replies.shift();
    if (!next) throw new Error("Unexpected provider request");
    return next;
  });
  const tokens = new TokenCache(env, async () => "", {
    issue: async () => {
      events.push("issue");
      return { access_token: crypto.randomUUID(), expires_in: 3600 };
    },
  });
  const { inbox, archive, junkemail, deleteditems, sentitems, drafts } = FOLDER_IDS;
  const gmail = new GmailClient(env, tokens, retry);
  const graph = new GraphClient(env, tokens, { value: { inbox, archive, junkemail, deleteditems, sentitems, drafts } }, retry);
  const ctx: ToolCtx = { provider, gmail, graph, alias: "mailbox", email, accounts: [], baseUrl: "https://example.test" };
  return { ctx, urls, client: provider === "google" ? gmail : graph };
}

describe("Search summaries", () => {
  it("only requests the Gmail headers and metadata used to summarise a thread", async () => {
    const common = { threadId: "t1", to: email, labels: ["INBOX", "UNREAD"] };
    const first = gmailMessage({ ...common, id: "m1", from: "a@example.test", subject: "Original", body: "First", messageId: "<1@example.test>" });
    const last = gmailMessage({ ...common, id: "m2", from: "b@example.test", subject: "Re: Original", body: "Latest", messageId: "<2@example.test>", date: "Tue, 24 Nov 2026 09:00:00 +0000" });
    const messages = [first, last].map(({ id, labelIds, snippet, payload }) => ({
      id, labelIds, snippet, payload: { headers: payload.headers.filter((h) => ["Subject", "From", "Date"].includes(h.name)) },
    }));
    const { ctx, urls } = fixture("google", [
      Response.json({ threads: [{ id: "t1" }], nextPageToken: "next" }),
      Response.json({ messages }),
    ]);
    const result = await search.handler(ctx, { query: "is:unread", max_results: 1, include_spam_trash: true, detail: "full" });
    expect(urls.map((u) => u.pathname)).toEqual(["/gmail/v1/users/me/threads", "/gmail/v1/users/me/threads/t1"]);
    expect(urls[0].searchParams.get("includeSpamTrash")).toBe("true");
    const query = urls[1].searchParams;
    expect(query.get("format")).toBe("metadata");
    expect(query.getAll("metadataHeaders")).toEqual(["Subject", "From", "Date"]);
    expect(query.get("fields")).toBe("messages(id,labelIds,snippet,payload(headers(name,value)))");
    expect(result).toEqual({
      account: "mailbox", more: true,
      threads: [{ thread_id: "t1", subject: "Original", from: "b@example.test", date: "Tue, 24 Nov 2026 09:00:00 +0000", messages: 2, labels: common.labels, snippet: "Latest" }],
    });
  });

  it("keeps full thread reads and reply metadata unrestricted", async () => {
    const { ctx, urls } = fixture("google", [Response.json({}), Response.json({})]);
    await ctx.gmail.getThread("t1");
    await ctx.gmail.getThread("t1", "metadata");
    expect(urls.map((u) => u.search)).toEqual(["?format=full", "?format=metadata"]);
  });

  it.each(["mailbox", "junkemail", "deleteditems", "none"])("retains Outlook pagination when the next page belongs to %s", async (source) => {
    const message = msMessage({ id: "m1", conv: "c1", from: "a@example.test", to: email, subject: "Original", body: "Preview" });
    const pages = ["mailbox", "junkemail", "deleteditems"].map((name) => Response.json({
      value: [message], ...(name === source ? { "@odata.nextLink": "https://graph.example.test/next" } : {}),
    }));
    const { ctx, urls } = fixture("microsoft", pages);
    const result = await search.outlook!(ctx, { query: "Original", max_results: 5, include_spam_trash: true });
    expect(urls.map((u) => u.pathname)).toEqual(["/v1.0/me/messages", "/v1.0/me/mailFolders/junkemail/messages", "/v1.0/me/mailFolders/deleteditems/messages"]);
    expect(result).toEqual({
      account: "mailbox", ...(source === "none" ? {} : { more: true }),
      threads: [{ thread_id: "c1", subject: "Original", from: "a@example.test", date: message.receivedDateTime, messages: 1, labels: ["INBOX", "UNREAD"], snippet: "Preview" }],
    });
  });
});

describe.each(["google", "microsoft"] as const)("%s authentication retries", (provider) => {
  it("releases the unused response before refreshing and stops on another 401", async () => {
    const events: string[] = [];
    const body = new ReadableStream<Uint8Array>({ cancel() { events.push("cancel"); } });
    const { client } = fixture(provider, [
      new Response(body, { status: 401 }),
      Response.json({ error: { message: "Second refusal" } }, { status: 401 }),
    ], events);
    await expect(client.request("GET", "messages")).rejects.toMatchObject({ status: 401, message: "Second refusal" });
    expect(events).toEqual(["issue", "request", "cancel", "issue", "request"]);
  });

  it("still refreshes once when discarding a refused response fails", async () => {
    const events: string[] = [];
    const body = new ReadableStream<Uint8Array>({ cancel() { events.push("cancel"); throw new Error("Stream closed"); } });
    const { client } = fixture(provider, [new Response(body, { status: 401 }), Response.json({ ok: true })], events);
    await expect(client.request("GET", "messages")).resolves.toEqual({ ok: true });
    expect(events).toEqual(["issue", "request", "cancel", "issue", "request"]);
  });

  it("retains the original refusal and makes one request when retries are disabled", async () => {
    const events: string[] = [];
    const { client } = fixture(provider, [Response.json({ error: { message: "Refused" } }, { status: 401 })], events, false);
    await expect(client.request("GET", "messages")).rejects.toMatchObject({ status: 401, message: "Refused" });
    expect(events).toEqual(["issue", "request"]);
  });
});
