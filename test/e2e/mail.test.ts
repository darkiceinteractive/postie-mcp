import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { fake, gmailMessage, registerGoogleArea } from "../fake-google";
import { journey } from "./connector";

type Draft = { raw: string; threadId: string };
const drafts = new Map<string, Draft>();
const sent: Draft[] = [];
const labels = [{ id: "Label_7", name: "Clients", type: "user" }, { id: "INBOX", name: "INBOX", type: "system" }];
const filters: any[] = [];
let sequence = 0;

// The shared fake returns canned write responses. This stateful extension lets the journey
// check the effects of its writes and never calls a real provider.
function installMailWrites() {
  registerGoogleArea(http.all(/^https:\/\/(?:gmail\.test|gmail\.googleapis\.com)\/gmail\/v1\/users\/me\/(.*)$/, async ({ request }) => {
    const path = new URL(request.url).pathname.replace("/gmail/v1/users/me/", "");
    const method = request.method;
    const handled = (path === "labels" || path.startsWith("drafts") || path.startsWith("settings/") || /^threads\/[^/]+\/(modify|trash|untrash)$/.test(path));
    if (!handled) return;
    const text = method === "GET" || method === "DELETE" ? "" : await request.text();
    const body = text ? JSON.parse(text) : undefined;
    if (path === "labels") {
      if (method === "GET") return HttpResponse.json({ labels });
      const label = { id: `Label_${++sequence}`, name: body.name, type: "user" };
      labels.push(label);
      return HttpResponse.json(label);
    }
    const match = /^threads\/([^/]+)\/(modify|trash|untrash)$/.exec(path);
    if (match) {
      const thread = (fake.mailboxes["google@example.test"] ?? []).find((t) => t[0].threadId === match[1]);
      if (!thread) return HttpResponse.json({ error: { message: "not found" } }, { status: 404 });
      for (const message of thread) {
        const add = match[2] === "trash" ? ["TRASH"] : match[2] === "untrash" ? [] : body.addLabelIds ?? [];
        const remove = match[2] === "untrash" ? ["TRASH"] : match[2] === "trash" ? ["INBOX"] : body.removeLabelIds ?? [];
        message.labelIds = [...new Set([...message.labelIds.filter((id) => !remove.includes(id)), ...add])] as string[];
      }
      return HttpResponse.json({ id: match[1] });
    }
    if (path === "drafts" && method === "POST") {
      const id = `draft${++sequence}`;
      const draft = { raw: body.message.raw as string, threadId: body.message.threadId ?? `thread${sequence}` };
      drafts.set(id, draft);
      return HttpResponse.json({ id, message: { id: `message${sequence}`, threadId: draft.threadId } });
    }
    if (path === "drafts/send" && method === "POST") {
      const draft = drafts.get(body.id);
      if (!draft) return HttpResponse.json({ error: { message: "not found" } }, { status: 404 });
      drafts.delete(body.id);
      sent.push(draft);
      return HttpResponse.json({ id: "sent1", threadId: draft.threadId });
    }
    const draftMatch = /^drafts\/([^/]+)$/.exec(path);
    if (draftMatch) {
      const id = draftMatch[1];
      const draft = drafts.get(id);
      if (!draft) return HttpResponse.json({ error: { message: "not found" } }, { status: 404 });
      if (method === "DELETE") { drafts.delete(id); return HttpResponse.json({}); }
      if (method === "PUT") {
        draft.raw = body.message.raw;
        return HttpResponse.json({ id, message: { threadId: draft.threadId } });
      }
      const text = decodeRaw(draft.raw);
      const headers = text.split("\r\n").filter((line) => /^[\w-]+: /.test(line)).map((line) => {
        const at = line.indexOf(": ");
        return { name: line.slice(0, at), value: line.slice(at + 2) };
      });
      return HttpResponse.json({ id, message: { threadId: draft.threadId, payload: { headers } } });
    }
    if (path === "settings/filters") {
      if (method === "GET") return HttpResponse.json({ filter: filters });
      const filter = { id: `filter${++sequence}`, ...body };
      filters.push(filter);
      return HttpResponse.json(filter);
    }
    if (path === "settings/sendAs") return HttpResponse.json({ sendAs: [{ sendAsEmail: "google@example.test", isPrimary: true }] });
    return HttpResponse.json({ error: { message: `unhandled ${path}` } }, { status: 404 });
  }));
}

function decodeRaw(raw: string) {
  return decodeURIComponent(escape(atob(raw.replace(/-/g, "+").replace(/_/g, "/"))));
}

function draftBody(raw: string) {
  return decodeURIComponent(escape(atob(decodeRaw(raw).split("\r\n\r\n")[1].replace(/\s/g, ""))));
}

journey("mail", async ({ call, account, email }) => {
  // Given a connected account with one received message and a text attachment.
  drafts.clear(); sent.length = 0; filters.length = 0; sequence = 10;
  fake.mailboxes[email] = [[gmailMessage({ id: "m1", threadId: "t1", from: "alice@example.test", to: email, subject: "Journey", body: "Hello from Alice", messageId: "<m1@example.test>", labels: ["INBOX", "UNREAD"] })]];

  // When the owner reads the mailbox, then the message and its attachment are returned.
  const found = await call("search", { account, query: "Journey" });
  expect(found.threads).toEqual(expect.arrayContaining([expect.objectContaining({ thread_id: "t1", subject: "Journey" })]));
  const cursor = await call("check_new_mail", { account });
  expect(cursor.cursor).toBeTruthy();
  fake.mailboxes[email].push([gmailMessage({ id: "new1", threadId: "newthread", from: "eve@example.test", to: email, subject: "New mail", body: "Private body", messageId: "<new1@example.test>", date: new Date(Date.now() + 1000).toUTCString() })]);
  const next = await call("check_new_mail", { account, cursor: cursor.cursor });
  expect(next.messages).toEqual([expect.objectContaining({ message_id: "new1", thread_id: "newthread", headers: expect.stringContaining("Subject: New mail") })]);
  expect(next.messages[0].headers).not.toContain("Private body");
  expect((await call("check_new_mail", { account, cursor: next.cursor })).messages).toEqual([]);
  const thread = await call("get_thread", { account, thread_id: "t1" });
  expect(thread.messages[0]).toMatchObject({ message_id: "m1", subject: "Journey" });
  expect(thread.messages[0].body).toContain("Hello from Alice");
  expect(thread.messages[0].attachments[0].attachment_id).toBe("att1");
  expect((await call("get_attachment", { account, message_id: "m1", attachment_id: "att1", as_text: true })).text).toContain("hello attachment");
  expect((await call("list_labels", { account })).labels).toEqual(expect.arrayContaining([expect.objectContaining({ name: "Clients" })]));

  // When the owner organises the thread, then subsequent reads reflect each change.
  const label = await call("create_label", { account, name: "Journey label" });
  expect((await call("list_labels", { account })).labels).toEqual(expect.arrayContaining([expect.objectContaining({ id: label.id, name: "Journey label" })]));
  await call("modify_labels", { account, thread_id: "t1", add: ["Journey label"] });
  await call("mark_read", { account, thread_id: "t1" });
  await call("star", { account, thread_id: "t1" });
  await call("archive", { account, thread_id: "t1" });
  const message = (await call("get_thread", { account, thread_id: "t1" })).messages[0];
  expect(message.labels).toEqual(expect.arrayContaining([label.id, "STARRED"]));
  expect(message.labels).not.toContain("INBOX");
  expect(message.labels).not.toContain("UNREAD");
  expect((await call("trash", { account, thread_id: "t1" })).trashed).toBe(true);
  expect((await call("get_thread", { account, thread_id: "t1" })).messages[0].labels).toContain("TRASH");
  expect((await call("untrash", { account, thread_id: "t1" })).trashed).toBe(false);
  expect((await call("get_thread", { account, thread_id: "t1" })).messages[0].labels).not.toContain("TRASH");

  // Draft, reply, forward, update, delete and send all stay inside the fake provider.
  const draft = await call("create_draft", { account, to: ["bob@example.test"], subject: "Draft subject", body: "First body" });
  expect(draftBody(drafts.get(draft.draft_id)!.raw)).toContain("First body");
  const reply = await call("reply_draft", { account, thread_id: "t1", body: "Reply body" });
  expect(reply.to).toEqual(["alice@example.test"]);
  expect(decodeRaw(drafts.get(reply.draft_id)!.raw)).toContain("In-Reply-To: <m1@example.test>");
  expect(draftBody(drafts.get(reply.draft_id)!.raw)).toContain("Reply body");
  const forward = await call("forward_draft", { account, message_id: "m1", to: ["bob@example.test"], body: "For you" });
  expect(decodeRaw(drafts.get(forward.draft_id)!.raw)).toContain("To: bob@example.test");
  expect(draftBody(drafts.get(forward.draft_id)!.raw)).toContain("Hello from Alice");
  await call("update_draft", { account, draft_id: draft.draft_id, body: "Updated body" });
  const updated = decodeRaw(drafts.get(draft.draft_id)!.raw);
  expect(draftBody(drafts.get(draft.draft_id)!.raw)).toContain("Updated body");
  expect(updated).toContain("Subject: Draft subject");
  expect((await call("delete_draft", { account, draft_id: forward.draft_id })).deleted).toBe(true);
  expect(drafts.has(forward.draft_id)).toBe(false);
  expect((await call("send_draft", { account, draft_id: draft.draft_id })).sent).toBe(true);
  expect(drafts.has(draft.draft_id)).toBe(false);
  expect(draftBody(sent[0].raw)).toContain("Updated body");

  const filter = await call("create_filter", { account, from: "alice@example.test", add_label: "Journey label", archive: true });
  expect((await call("list_filters", { account })).filter).toEqual(expect.arrayContaining([expect.objectContaining({ id: filter.filter_id, criteria: { from: "alice@example.test" }, action: { addLabelIds: [label.id], removeLabelIds: ["INBOX"] } })]));
  expect((await call("list_send_as", { account })).sendAs).toEqual(expect.arrayContaining([expect.objectContaining({ sendAsEmail: email })]));
  expect((await call("add_account")).url).toMatch(/^https?:\/\//);
}, installMailWrites);
