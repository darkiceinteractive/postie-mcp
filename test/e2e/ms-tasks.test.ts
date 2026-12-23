import { expect } from "vitest";
import { msFake, TODO_DEFAULT_LIST } from "../fake-microsoft";
import { microsoftJourney } from "./microsoft";

microsoftJourney("tasks", async ({ call, deny, account, email }) => {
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
  expect(msFake.todoTasks[email].some((t) => t.id === task_id)).toBe(false);
  expect(await deny("delete_task_list", { account, list_id: TODO_DEFAULT_LIST })).toMatch(/default task list/);
  expect((await call("delete_task_list", { account, list_id })).deleted).toBe(true);
  expect(msFake.todoLists[email].some((l) => l.id === list_id)).toBe(false);
});
