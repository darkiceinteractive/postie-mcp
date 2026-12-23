import { expect } from "vitest";
import { fake } from "../fake-google";
import { journey } from "./connector";

journey("tasks", async ({ call, account, email }) => {
  expect((await call("list_task_lists", { account })).lists.length).toBeGreaterThan(0);
  const list_id = (await call("create_task_list", { account, name: "Projects" })).list.id;
  expect((await call("rename_task_list", { account, list_id, name: "Home" })).list.name).toContain("Home");
  expect((await call("list_task_lists", { account })).lists).toEqual(expect.arrayContaining([expect.objectContaining({ id: list_id, name: expect.stringContaining("Home") })]));
  const task_id = (await call("create_task", { account, list: list_id, title: "Book appointment" })).task.id;
  expect((await call("list_tasks", { account, list: list_id })).tasks).toEqual(expect.arrayContaining([expect.objectContaining({ id: task_id })]));
  expect((await call("get_task", { account, list_id, task_id })).task.title).toContain("Book appointment");
  await call("update_task", { account, list_id, task_id, title: "Book follow-up" });
  expect((await call("get_task", { account, list_id, task_id })).task.title).toContain("Book follow-up");
  await call("complete_task", { account, list_id, task_id });
  expect((await call("get_task", { account, list_id, task_id })).task.status).toBe("done");
  expect((await call("delete_task", { account, list_id, task_id })).deleted).toBe(true);
  expect((fake.tasks[email]?.[list_id] ?? []).find((t) => t.id === task_id)?.deleted).toBe(true);
  expect((await call("delete_task_list", { account, list_id })).deleted).toBe(true);
  expect(fake.taskLists[email].some((l) => l.id === list_id)).toBe(false);
});
