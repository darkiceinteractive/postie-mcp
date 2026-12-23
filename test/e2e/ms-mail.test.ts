import { expect } from "vitest";
import { FOLDER_IDS, msFake, msMessage } from "../fake-microsoft";
import { microsoftJourney } from "./microsoft";

microsoftJourney("mail", async ({ call, deny, account, email }) => {
  // Given one received message in the connected fake mailbox.
  msFake.mailboxes[email] = [msMessage({ id: "m1", conv: "c1", from: "Alice <alice@example.test>", to: email, subject: "Journey", body: "Hello", attachments: true })];
  const box = msFake.mailboxes[email];
  expect((await call("search", { account, query: "Journey" })).threads).toEqual(expect.arrayContaining([expect.objectContaining({ thread_id: "c1" })]));
  const initial = await call("check_new_mail", { account });
  expect(initial.cursor).toBeTruthy();
  box.push(msMessage({ id: "new1", conv: "newconv", from: "eve@example.test", to: email, subject: "New mail", body: "Private body", date: new Date(Date.now() + 5000).toISOString() }));
  const next = await call("check_new_mail", { account, cursor: initial.cursor });
  expect(next.messages).toEqual([expect.objectContaining({ message_id: "new1", thread_id: "newconv", headers: expect.stringContaining("Subject: New mail") })]);
  expect(next.messages[0].headers).not.toContain("Private body");
  expect((await call("check_new_mail", { account, cursor: next.cursor })).messages).toEqual([]);
  const thread = await call("get_thread", { account, thread_id: "c1" });
  expect(thread.messages[0].body).toContain("Hello");
  expect(thread.messages[0].attachments[0].attachment_id).toBe("msatt1");
  expect((await call("get_attachment", { account, message_id: "m1", attachment_id: "msatt1", as_text: true })).text).toContain("hello attachment");
  expect((await call("list_labels", { account })).labels).toEqual(expect.arrayContaining([expect.objectContaining({ name: "Clients" })]));
  const label = await call("create_label", { account, name: "Journey label" });
  expect(label.name).toBe("Journey label");
  await call("modify_labels", { account, thread_id: "c1", add: ["Journey label"] });
  expect(box[0].categories).toContain("Journey label");
  await call("mark_read", { account, thread_id: "c1" });
  expect(box[0].isRead).toBe(true);
  await call("star", { account, thread_id: "c1" });
  expect(box[0].flag.flagStatus).toBe("flagged");
  await call("archive", { account, thread_id: "c1" });
  expect(box[0].parentFolderId).toBe(FOLDER_IDS.archive);
  expect((await call("trash", { account, thread_id: "c1" })).trashed).toBe(true);
  expect(box[0].parentFolderId).toBe(FOLDER_IDS.deleteditems);
  expect((await call("untrash", { account, thread_id: "c1" })).trashed).toBe(false);
  expect(box[0].parentFolderId).toBe(FOLDER_IDS.inbox);

  // The complete draft lifecycle stays in the fake Graph mailbox.
  const draft = await call("create_draft", { account, to: ["bob@example.test"], subject: "Draft", body: "First" });
  expect(box.find((m) => m.id === draft.draft_id)?.body.content).toBe("First");
  const reply = await call("reply_draft", { account, thread_id: "c1", body: "Reply" });
  expect(reply.to).toContain("alice@example.test");
  const forward = await call("forward_draft", { account, message_id: "m1", to: ["bob@example.test"], body: "Forward" });
  expect(box.find((m) => m.id === forward.draft_id)?.isDraft).toBe(true);
  await call("update_draft", { account, draft_id: draft.draft_id, body: "Updated" });
  expect(box.find((m) => m.id === draft.draft_id)?.body.content).toBe("Updated");
  expect((await call("delete_draft", { account, draft_id: forward.draft_id })).deleted).toBe(true);
  expect(box.find((m) => m.id === forward.draft_id)).toBeUndefined();
  expect((await call("send_draft", { account, draft_id: draft.draft_id })).sent).toBe(true);
  expect(box.find((m) => m.id === draft.draft_id)?.isDraft).toBe(false);

  const filter = await call("create_filter", { account, from: "alice@example.test", add_label: "Clients", archive: true });
  expect(filter.filter_id).toBeTruthy();
  expect(msFake.calls.find((c) => c.path === "mailFolders/inbox/messageRules" && c.method === "POST")?.body).toMatchObject({ conditions: { fromAddresses: [{ emailAddress: { address: "alice@example.test" } }] }, actions: { assignCategories: ["Clients"], moveToFolder: FOLDER_IDS.archive } });
  expect((await call("list_filters", { account })).rules).toEqual(expect.arrayContaining([expect.objectContaining({ id: filter.filter_id, conditions: { fromAddresses: [{ emailAddress: { address: "alice@example.test" } }] }, actions: { assignCategories: ["Clients"], moveToFolder: FOLDER_IDS.archive } })]));
  expect(await deny("list_send_as", { account })).toMatch(/not available for Microsoft/i);
  expect((await call("add_account")).url).toMatch(/^https?:\/\//);
});
