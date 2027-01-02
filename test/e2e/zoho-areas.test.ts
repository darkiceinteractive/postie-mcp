import { expect } from "vitest";
import { zohoJourney } from "./zoho";
import { zohoFake } from "../fake-zoho";

zohoJourney("calendar", async (context) => {
  const { account, call, deny } = context;
  const calendars = await call("list_calendars", { account });
  expect(calendars.calendars).toMatchObject([{ id: "main", can_edit: false }]);
  const calendar_id = calendars.calendars[0].id;
  const { events } = await call("list_events", { account, calendar_id, start: "2026-12-13T00:00:00+10:00", end: "2026-12-14T00:00:00+10:00" });
  expect(events).toMatchObject([{ id: "event1", title: "Example" }]);
  const args = { account, calendar_id, event_id: events[0].id };
  expect((await call("get_event", args)).event).toMatchObject({ id: events[0].id, start: events[0].start });
  const start = "2026-12-13T12:00:00+10:00", end = "2026-12-13T13:00:00+10:00";
  expect((await call("find_free_time", { account, start, end, duration_minutes: 30 })).free).toHaveLength(1);
  const created = (await call("create_event", { account, calendar_id, title: "New event", start, end })).event;
  expect(created.title).toBe("New event");
  const changed = await call("update_event", { account, calendar_id, event_id: created.id, title: "Changed event" });
  expect(changed.event.title).toBe("Changed event");
  expect((await call("delete_event", { account, calendar_id, event_id: created.id })).deleted).toBe(true);
  expect(zohoFake.calendarEvents["zoho@example.test"].some(e => e.uid === created.id)).toBe(false);
  const change = (context as typeof context & { change: (target: { group: string }, on: boolean) => Promise<void> }).change;
  await change({ group: "invite" }, false);
  const beforeResponse = zohoFake.serviceCalls.length;
  expect(await deny("respond_event", { ...args, response: "accept" })).toContain("switched off");
  expect(zohoFake.serviceCalls).toHaveLength(beforeResponse);
  await change({ group: "invite" }, true);
  expect(await call("respond_event", { ...args, response: "accept" })).toMatchObject({ event_id: "event1", response: "accept" });
  expect(zohoFake.calendarEvents["zoho@example.test"].find(e => e.uid === "event1").rsvp).toBe("ACCEPTED");
  expect(await deny("respond_event", { ...args, response: "decline", comment: "Sorry" })).toContain("does not support a note");
});

zohoJourney("contacts", async ({ account, call, deny }) => {
  expect((await call("list_contact_groups", { account })).groups).toEqual([{ id: "1", name: "Work" }]);
  const { contacts } = await call("search_contacts", { account, query: "Sam" });
  expect(contacts).toMatchObject([{ id: "123", writable: false }]);
  const args = { account, contact_id: contacts[0].id };
  expect((await call("get_contact", args)).contact).toMatchObject({ name: "Sam" });
  const created = (await call("create_contact", { account, given_name: "Taylor", emails: ["taylor@example.test"] })).contact;
  expect(created).toMatchObject({ name: "Taylor", emails: ["taylor@example.test"] });
  const changed = (await call("update_contact", { account, contact_id: created.id, company: "Example Co" })).contact;
  expect(changed).toMatchObject({ name: "Taylor", emails: ["taylor@example.test"], company: "Example Co", writable: true });
  expect((await call("delete_contact", { account, contact_id: created.id })).deleted).toBe(true);
  expect(zohoFake.contactRows["zoho@example.test"].some(c => c.contact_id === created.id)).toBe(false);
  expect(await deny("update_contact", { ...args, given_name: "Changed" })).toContain("writable");
});

zohoJourney("tasks", async ({ account, call, deny }) => {
  const { tasks } = await call("list_tasks", { account });
  expect(tasks).toMatchObject([{ id: "123", list_id: "456", due: "2018-03-28" }]);
  const args = { account, task_id: tasks[0].id, list_id: tasks[0].list_id };
  expect((await call("get_task", args)).task).toMatchObject({ id: "123", title: expect.stringContaining("Example") });
  const created = (await call("create_task", { account, title: "New task" })).task;
  const target = { account, task_id: created.id, list_id: created.list_id };
  expect((await call("update_task", { ...target, title: "Changed task" })).task.title).toContain("Changed task");
  expect((await call("complete_task", target)).task.status).toBe("done");
  expect((await call("delete_task", target)).deleted).toBe(true);
  expect(zohoFake.taskRows["zoho@example.test"].some(t => t.id === created.id)).toBe(false);
  expect(await call("list_task_lists", { account })).toMatchObject({ partial: true, lists: [{ id: "456", default: null }] });
  expect(await deny("create_task_list", { account, name: "Example" })).toContain("not available");
});

zohoJourney("files", async ({ account, call, deny }) => {
  const { files } = await call("list_folder", { account });
  expect(files).toMatchObject([{ id: "doc", name: "Document", owned_by_me: true }]);
  const args = { account, file_id: files[0].id };
  expect((await call("get_file", args)).file).toMatchObject({ id: "doc", sharing_truncated: true });
  expect((await call("search_files", { account, query: "Document" })).files).toMatchObject([{ id: "doc" }]);
  expect((await call("read_file", { ...args, as_text: true })).text).toContain("hello");
  const folder = (await call("create_folder", { account, name: "New folder" })).file;
  const uploaded = (await call("upload_file", { account, parent_id: folder.id, name: "hello.txt", content: "hello", encoding: "text" })).file;
  const changed = (await call("rename_file", { account, file_id: uploaded.id, name: "renamed.txt" })).file;
  expect(changed.name).toBe("renamed.txt");
  expect((await call("move_file", { account, file_id: uploaded.id, folder_id: "folder" })).file.parent_id).toBe("folder");
  expect((await call("share_file", { ...args, with: ["person@example.test"], role: "reader", notify: false })).shared_with).toEqual(["person@example.test"]);
  expect((await call("trash_file", { account, file_id: uploaded.id })).trashed).toBe(true);
  expect(zohoFake.workdriveFiles["zoho@example.test"].find(f => f.id === uploaded.id).attributes.status).toBe("51");
});
