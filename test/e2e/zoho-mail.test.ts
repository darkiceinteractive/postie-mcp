import { expect } from "vitest";
import { ZOHO_FOLDER_IDS, zohoFake, zohoMessage } from "../fake-zoho";
import { zohoJourney } from "./zoho";

zohoJourney("mail", async ({ call, deny, account, email }) => {
  // Given a connected fake mailbox with a conversation and an independent message.
  const box = zohoFake.mailboxes[email];
  box.messages.push(
    zohoMessage({ id: "201", thread: "7001", from: "Alice <alice@example.test>", to: email, subject: "Journey", body: "Hello", attachments: [{ attachmentId: "3001", attachmentName: "notes.txt", attachmentSize: 5, data: btoa("hello") }] }),
    zohoMessage({ id: "203", from: "Bob <bob@example.test>", to: email, subject: "Separate", body: "Other" }),
  );
  expect((await call("search", { account, query: "subject:Journey" })).threads).toEqual(expect.arrayContaining([expect.objectContaining({ thread_id: "7001" })]));
  const initial = await call("check_new_mail", { account });
  expect(initial.cursor).toBeTruthy();
  box.messages.push(zohoMessage({ id: "301", from: "eve@example.test", to: email, subject: "New mail", body: "Private body", date: new Date(Date.now() + 1000).toISOString() }));
  const next = await call("check_new_mail", { account, cursor: initial.cursor });
  expect(next.messages).toEqual([expect.objectContaining({ message_id: `${ZOHO_FOLDER_IDS.inbox}_301`, headers: expect.stringContaining("Subject: New mail") })]);
  expect(next.messages[0].headers).not.toContain("Private body");
  expect((await call("check_new_mail", { account, cursor: next.cursor })).messages).toEqual([]);
  const thread = await call("get_thread", { account, thread_id: "7001" });
  expect(thread.messages[0].body).toContain("Hello");
  expect(thread.messages[0].attachments[0].attachment_id).toBe("3001");
  const messageId = `${ZOHO_FOLDER_IDS.inbox}_201`;
  expect((await call("get_attachment", { account, message_id: messageId, attachment_id: "3001", as_text: true })).text).toContain("hello");
  expect((await call("list_labels", { account })).labels).toEqual(expect.arrayContaining([expect.objectContaining({ name: "Clients" })]));
  const label = await call("create_label", { account, name: "Journey label" });
  expect(label.name).toBe("Journey label");
  expect((await call("list_labels", { account })).labels).toEqual(expect.arrayContaining([expect.objectContaining({ name: "Journey label" })]));
  await call("modify_labels", { account, thread_id: "7001", add: ["Clients"] });
  expect(box.messages[0].labelIds).toContain(box.labels.find((l) => l.displayName === "Clients")!.labelId);
  await call("mark_read", { account, thread_id: "7001" });
  expect(box.messages[0].status).toBe("1");
  await call("star", { account, thread_id: "7001" });
  expect(box.messages[0].flagid).toBe("important");
  await call("archive", { account, thread_id: "7001" });
  expect(box.messages[0].archived).toBe(true);
  const trashed = await call("trash", { account, thread_id: `m${ZOHO_FOLDER_IDS.inbox}_203` });
  expect(trashed.trashed).toBe(true);
  expect(box.messages.find((m) => m.messageId === "203")!.folderId).toBe(ZOHO_FOLDER_IDS.trash);
  expect((await call("untrash", { account, thread_id: trashed.thread_id })).trashed).toBe(false);
  expect(box.messages.find((m) => m.messageId === "203")!.folderId).toBe(ZOHO_FOLDER_IDS.inbox);

  const draft = await call("create_draft", { account, to: ["bob@example.test"], subject: "Draft", body: "First" });
  expect(draft.draft_id).toMatch(new RegExp(`^${ZOHO_FOLDER_IDS.drafts}_`));
  const reply = await call("reply_draft", { account, thread_id: "7001", body: "Reply" });
  expect(reply.to).toEqual(["alice@example.test"]);
  expect(box.messages.find((m) => m.messageId === reply.draft_id.split("_")[1])).toMatchObject({ folderId: ZOHO_FOLDER_IDS.drafts, content: "Reply" });
  const forward = await call("forward_draft", { account, message_id: messageId, to: ["bob@example.test"], body: "Forward" });
  expect(forward.draft_id).toBeTruthy();
  const forwarded = box.messages.find((m) => m.messageId === forward.draft_id.split("_")[1]);
  expect(forwarded).toMatchObject({ folderId: ZOHO_FOLDER_IDS.drafts });
  expect(forwarded?.content).toContain("Forward");
  expect(forwarded?.content).toContain("Hello");
  const updated = await call("update_draft", { account, draft_id: draft.draft_id, body: "Updated" });
  expect(updated.draft_id).not.toBe(draft.draft_id);
  expect((await call("delete_draft", { account, draft_id: forward.draft_id })).deleted).toBe(true);
  expect(box.messages.find((m) => m.messageId === forward.draft_id.split("_")[1] && m.folderId === ZOHO_FOLDER_IDS.drafts)).toBeUndefined();
  expect((await call("send_draft", { account, draft_id: updated.draft_id })).sent).toBe(true);
  expect(zohoFake.sent).toEqual(expect.arrayContaining([expect.objectContaining({ toAddress: "bob@example.test", subject: "Draft", content: "Updated" })]));
  const sendAs = await call("list_send_as", { account });
  expect(sendAs.sendAs).toEqual(expect.arrayContaining([expect.objectContaining({ sendAsEmail: email, enabled: true })]));
  for (const [name, args] of [["list_filters", {}], ["create_filter", { from: "alice@example.test" }]] as const) {
    expect(await deny(name, { account, ...args })).toMatch(/not available for Zoho/i);
  }
  expect((await call("add_account")).url).toMatch(/^https?:\/\//);
});
