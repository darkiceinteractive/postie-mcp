import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { http, HttpResponse } from "msw";
import type { Provider } from "../src/mail-tools";
import { connect, fresh } from "./e2e/connector";
import { fake, gmailMessage, installFake, OWNER, registerGoogleArea } from "./fake-google";
import { FOLDER_IDS, msFake, msMessage, MS_CLIENT_ID, MS_CLIENT_SECRET } from "./fake-microsoft";
import { zohoFake, zohoMessage, ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_FOLDER_IDS } from "./fake-zoho";
import { stub } from "./helpers";
import { go, ORIGIN, rpc, uiLogin } from "./mcp-client";

const A = { alias: "alpha", email: "alpha@example.test", thread: "701", id: "101", subject: "OrchidParcel", body: "Private note from mailbox A" };
const B = { alias: "bravo", email: "bravo@example.test", thread: "702", id: "102", subject: "MapleInvoice", body: "Separate note from mailbox B" };
const to = ["recipient@example.test"];
const path = "/mcp/mail";

// The shared fake accepts every draft ID. Model mailbox-scoped lookup and send here
// so we can observe which account Postie actually used for the request.
const gmailDrafts = new Map<string, { owner: string; raw: string }>();
const gmailSent: string[] = [];
beforeAll(() => {
  registerGoogleArea(
    http.post("https://gmail.test/gmail/v1/users/me/drafts", async ({ request }) => {
      const auth = request.headers.get("authorization")?.replace("Bearer at-rt-", "") ?? "";
      const body = await request.json() as { message: { raw: string } };
      const id = "draft" + (gmailDrafts.size + gmailSent.length + 1);
      gmailDrafts.set(id, { owner: auth, raw: body.message.raw });
      fake.calls.push({ kind: "gmail", method: "POST", path: "drafts", auth, body });
      return HttpResponse.json({ id, message: { id: "msg-" + id, threadId: "thread-" + id } });
    }),
    http.post("https://gmail.test/gmail/v1/users/me/drafts/send", async ({ request }) => {
      const auth = request.headers.get("authorization")?.replace("Bearer at-rt-", "") ?? "";
      const body = await request.json() as { id: string };
      fake.calls.push({ kind: "gmail", method: "POST", path: "drafts/send", auth, body });
      if (gmailDrafts.get(body.id)?.owner !== auth) return HttpResponse.json({ error: { message: "not found" } }, { status: 404 });
      gmailDrafts.delete(body.id);
      gmailSent.push(auth);
      return HttpResponse.json({ id: "sent-" + body.id, threadId: "thread-" + body.id });
    }),
    http.get("https://gmail.test/gmail/v1/users/me/drafts/:id", ({ request, params }) => {
      const auth = request.headers.get("authorization")?.replace("Bearer at-rt-", "") ?? "";
      const id = String(params.id);
      fake.calls.push({ kind: "gmail", method: "GET", path: "drafts/" + id, auth, body: undefined });
      if (gmailDrafts.get(id)?.owner !== auth) return HttpResponse.json({ error: { message: "not found" } }, { status: 404 });
      return HttpResponse.json({ id, message: { threadId: "thread-" + id, payload: { headers: [{ name: "To", value: to[0] }] } } });
    }),
  );
  installFake();
});
beforeEach(async () => { gmailDrafts.clear(); gmailSent.length = 0; await fresh(); });

function storedDraft(provider: Provider, email: string, id: string) {
  switch (provider) {
    case "google": return gmailDrafts.get(id)?.owner === email ? gmailDrafts.get(id) : undefined;
    case "microsoft": return msFake.mailboxes[email].find(m => m.id === id && m.isDraft);
    case "zoho": return zohoFake.mailboxes[email].messages.find(m => m.folderId === ZOHO_FOLDER_IDS.drafts && m.folderId + "_" + m.messageId === id);
  }
}

function sentMailboxes(provider: Provider) {
  switch (provider) {
    case "google": return gmailSent;
    case "microsoft": return Object.entries(msFake.mailboxes).flatMap(([email, box]) =>
      box.filter(m => m.parentFolderId === FOLDER_IDS.sentitems).map(() => email));
    case "zoho": return zohoFake.sent.map(m => m.fromAddress);
  }
}

function mailboxCalls(provider: Provider) {
  switch (provider) {
    case "google": return fake.calls.filter(c => c.kind === "gmail").map(c => c.auth);
    case "microsoft": return msFake.calls.filter(c => c.kind === "graph").map(c => c.mailbox);
    case "zoho": return zohoFake.mailCalls().map(c => c.mailbox);
  }
}

async function pair(provider: Provider) {
  if (provider === "microsoft") await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  if (provider === "zoho") await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  const { jar } = await uiLogin(OWNER);
  for (const box of [A, B]) {
    const start = await go(jar, "/" + provider + "/start");
    expect(start.status).toBe(302);
    const query = new URL(start.headers.get("location")!).searchParams;
    const scope = query.get("scope")!;
    const code = "link-" + box.alias;
    const params = new URLSearchParams({ code, state: query.get("state")! });
    const { id, email, subject, body, thread } = box;
    const message = { id, from: "sender@example.test", to: email, subject, body };
    switch (provider) {
      case "google":
        fake.codes[code] = { sub: "google-" + id, email, scope, refresh: "rt-" + email };
        fake.mailboxes[email] = [[gmailMessage({ ...message, threadId: thread, messageId: "<" + id + "@example.test>" })]];
        break;
      case "microsoft":
        msFake.codes[code] = { id: "ms-" + id, email, scope, refresh: "msrt-" + email };
        msFake.mailboxes[email] = [msMessage({ ...message, conv: thread })];
        break;
      case "zoho":
        params.set("location", "au");
        zohoFake.codes[code] = { zuid: 8800000 + Number(id), email, scope: scope.replace(/,/g, " ") };
        zohoFake.mailbox(email).messages = [zohoMessage({ ...message, thread })];
        break;
    }
    const callback = await go(jar, "/" + provider + "/callback?" + params);
    expect(callback.headers.get("location")).toBe("/?linked=" + box.alias);
  }
  const accounts = await stub().listAccounts();
  expect(accounts).toHaveLength(2);
  for (const box of [A, B]) {
    expect(accounts.find(a => a.alias === box.alias)).toMatchObject({
      email: box.email, provider, status: "ok", groups: { read: true, draft: true, send: false },
    });
  }
  const { access_token } = await connect(path);
  async function call(name: string, account: string, args: Record<string, unknown>, refused = false) {
    const { res, body } = await rpc(access_token, "tools/call", { name, arguments: { account, ...args } }, path);
    expect(res.status).toBe(200);
    expect(body.result).toBeDefined();
    const text: string = body.result.content[0].text;
    expect(body.result.isError, name + " " + text).toBe(refused);
    return refused ? text : JSON.parse(text);
  }
  async function configure(alias: string, action: "switch" | "default" | "alias", body: Record<string, unknown>) {
    const { sub } = accounts.find(a => a.alias === alias)!;
    const result = await go(jar, "/api/accounts/" + encodeURIComponent(sub) + "/" + action, {
      method: "POST", headers: { origin: ORIGIN, "content-type": "application/json" }, body: JSON.stringify(body),
    });
    expect(result.status).toBe(200);
    await result.body?.cancel();
  }
  function change(alias: string, target: { group: "send" } | { tool: "send_draft" }, on: boolean) {
    return configure(alias, "switch", { ...target, on });
  }
  async function draft(alias: string) {
    const created = await call("create_draft", alias, { to, subject: "Draft for " + alias, body: "Local draft " + alias });
    expect(created).toMatchObject({ account: alias, draft_id: expect.any(String) });
    return created.draft_id as string;
  }
  async function denySend(draft_id: string) {
    const counts = () => [fake.calls.length, msFake.calls.length, zohoFake.calls.length];
    const before = counts();
    expect(await call("send_draft", B.alias, { draft_id }, true)).toMatch(/Refused for bravo: send_draft is switched off/);
    expect(counts()).toEqual(before);
    expect(fake.calls.filter(c => c.path === "drafts/send")).toHaveLength(0);
    expect(msFake.calls.filter(c => c.path.endsWith("/send"))).toHaveLength(0);
    expect(zohoFake.mailCalls().filter(c => c.method === "POST" && c.path === "messages" && c.body?.mode !== "draft")).toHaveLength(0);
    expect(zohoFake.sent).toHaveLength(0);
  }
  return { call, change, configure, draft, denySend };
}

for (const provider of ["google", "microsoft", "zoho"] as const) describe(provider + " · two linked mailboxes", () => {
  it("reads the known message in A and B’s own message, but B cannot search or open A’s message with Send off", async () => {
    const { call } = await pair(provider);
    const first = await call("get_thread", A.alias, { thread_id: A.thread });
    expect(first).toMatchObject({ account: A.alias, messages: [{ subject: A.subject, body: expect.stringContaining(A.body) }] });
    const found = await call("search", A.alias, { query: A.subject });
    expect(found.threads).toMatchObject([{ thread_id: A.thread, subject: A.subject }]);
    const start = mailboxCalls(provider).length;
    const other = await call("search", B.email, { query: A.subject });
    expect(other.account).toBe(B.alias);
    expect(JSON.stringify(other)).not.toContain(A.subject);
    expect(JSON.stringify(other)).not.toContain(A.body);
    expect(other.threads.map((t: { thread_id: string }) => t.thread_id)).not.toContain(A.thread);
    const denied = await call("get_thread", B.alias, { thread_id: A.thread }, true);
    expect(denied).toMatch(/not found|404/i);
    expect(denied).not.toContain(A.subject);
    expect(denied).not.toContain(A.body);
    const own = await call("get_thread", B.alias, { thread_id: B.thread });
    expect(own).toMatchObject({ account: B.alias, messages: [{ subject: B.subject, body: expect.stringContaining(B.body) }] });
    expect(new Set(mailboxCalls(provider).slice(start))).toEqual(new Set([B.email]));
  });

  it("refuses to draft a reply or forward in B using A’s thread or message ID", async () => {
    const { call } = await pair(provider);
    const known = await call("get_thread", A.alias, { thread_id: A.thread });
    const start = mailboxCalls(provider).length;
    const reply = await call("reply_draft", B.alias, { thread_id: A.thread, body: "Reply" }, true);
    const forward = await call("forward_draft", B.alias, { message_id: known.messages[0].message_id, to }, true);
    expect(reply).toMatch(/not found|no messages|404/i);
    expect(forward).toMatch(/not found|404/i);
    expect(new Set(mailboxCalls(provider).slice(start))).toEqual(new Set([B.email]));
    expect(gmailDrafts.size).toBe(0);
    expect(msFake.drafts).toBe(0);
    expect(zohoFake.mailboxes[B.email]?.messages.filter(m => m.folderId === ZOHO_FOLDER_IDS.drafts) ?? []).toHaveLength(0);
  });

  it("blocks B from editing or sending A’s draft even when Send is enabled on A", async () => {
    const { call, change, draft, denySend } = await pair(provider);
    await change(A.alias, { group: "send" }, true);
    const id = await draft(A.alias);
    const start = mailboxCalls(provider).length;
    expect(await call("update_draft", B.alias, { draft_id: id, body: "Wrong account" }, true)).toMatch(/not found|404/i);
    expect(new Set(mailboxCalls(provider).slice(start))).toEqual(new Set([B.email]));
    await denySend(id);
    expect(await call("update_draft", A.alias, { draft_id: id, body: "Owner edit" })).toMatchObject({ account: A.alias, draft_id: expect.any(String) });
  });

  it("uses B’s mailbox for A’s draft ID with both Send switches on, then sends only from renamed A", async () => {
    const { call, change, configure, draft } = await pair(provider);
    for (const box of [A, B]) await change(box.alias, { group: "send" }, true);
    const draft_id = await draft(A.alias);
    const other = await draft(B.alias);
    expect(other).not.toBe(draft_id);
    const originalA = structuredClone(storedDraft(provider, A.email, draft_id));
    const originalB = structuredClone(storedDraft(provider, B.email, other));
    expect(originalA).toBeDefined();
    expect(originalB).toBeDefined();

    await configure(B.alias, "default", {});
    await configure(A.alias, "alias", { alias: "renamed" });
    for (const account of [B.alias, "default"]) {
      const start = mailboxCalls(provider).length;
      const refusal = await call("send_draft", account, { draft_id }, true);
      expect(refusal).toMatch(/not found|404/i);
      expect(new Set(mailboxCalls(provider).slice(start))).toEqual(new Set([B.email]));
      expect(sentMailboxes(provider)).toEqual([]);
      expect(storedDraft(provider, A.email, draft_id)).toEqual(originalA);
      expect(storedDraft(provider, B.email, other)).toEqual(originalB);
    }

    const start = mailboxCalls(provider).length;
    expect(await call("send_draft", "renamed", { draft_id })).toMatchObject({ account: "renamed", sent: true });
    expect(new Set(mailboxCalls(provider).slice(start))).toEqual(new Set([A.email]));
    expect(sentMailboxes(provider)).toEqual([A.email]);
    expect(storedDraft(provider, A.email, draft_id)).toBeUndefined();
    expect(storedDraft(provider, B.email, other)).toEqual(originalB);
  });

  for (const target of [{ group: "send" }, { tool: "send_draft" }] as const) {
    it("blocks B’s own draft before any provider call when the " + ("group" in target ? "Send group" : "send_draft tool") + " is disabled after drafting", async () => {
      const { call, change, draft, denySend } = await pair(provider);
      await change(B.alias, { group: "send" }, true);
      const id = await draft(B.alias);
      await change(B.alias, target, false);
      await denySend(id);
      expect((await call("get_thread", B.email, { thread_id: B.thread })).messages[0].body).toContain(B.body);
    });
  }
});
