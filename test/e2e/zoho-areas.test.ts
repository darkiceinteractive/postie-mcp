import { expect } from "vitest";
import { zohoJourney } from "./zoho";
import { zohoFake } from "../fake-zoho";

zohoJourney("calendar", async ({ account, call, deny }) => {
  const calendars = await call("list_calendars", { account });
  expect(calendars.calendars).toMatchObject([{ id: "main", can_edit: false }]);
  const calendar_id = calendars.calendars[0].id;
  const { events } = await call("list_events", { account, calendar_id, start: "2026-12-13T00:00:00+10:00", end: "2026-12-14T00:00:00+10:00" });
  expect(events).toMatchObject([{ id: "event1", title: "Example" }]);
  const args = { account, calendar_id, event_id: events[0].id };
  expect((await call("get_event", args)).event).toMatchObject({ id: events[0].id, start: events[0].start });
  const before = zohoFake.serviceCalls.length;
  expect(await deny("delete_event", args)).toContain("not available");
  expect(zohoFake.serviceCalls).toHaveLength(before);
});

zohoJourney("contacts", async ({ account, call, deny }) => {
  expect((await call("list_contact_groups", { account })).groups).toEqual([{ id: "1", name: "Work" }]);
  const { contacts } = await call("search_contacts", { account, query: "Sam" });
  expect(contacts).toMatchObject([{ id: "123", writable: false }]);
  const args = { account, contact_id: contacts[0].id };
  expect((await call("get_contact", args)).contact).toMatchObject({ name: "Sam" });
  expect(await deny("delete_contact", args)).toContain("not available");
});

zohoJourney("tasks", async ({ account, call, deny }) => {
  const { tasks } = await call("list_tasks", { account });
  expect(tasks).toMatchObject([{ id: "123", list_id: "456", due: "2018-03-28" }]);
  const args = { account, task_id: tasks[0].id, list_id: tasks[0].list_id };
  expect((await call("get_task", args)).task).toMatchObject({ id: "123", title: expect.stringContaining("Example") });
  expect(await deny("delete_task", args)).toContain("not available");
});

zohoJourney("files", async ({ account, call, deny }) => {
  const { files } = await call("list_folder", { account });
  expect(files).toMatchObject([{ id: "doc", name: "Document", owned_by_me: true }]);
  const args = { account, file_id: files[0].id };
  expect((await call("get_file", args)).file).toMatchObject({ id: "doc", sharing_truncated: true });
  expect(await deny("trash_file", args)).toContain("not available");
});
