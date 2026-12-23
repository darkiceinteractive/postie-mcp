import { describe, expect, it, vi } from "vitest";
import { getTask, listTasks, listTaskLists, createTask, updateTask, completeTask, deleteTask } from "../src/zoho-tasks";
import type { ToolCtx } from "../src/tools";

const row = { id: "123", title: "Example", description: "Notes", status: "In Progress", project: { id: "456", name: "General" }, dueDate: "28/03/2018", priority: "Medium" };
function fixture(response: unknown) {
  const request = vi.fn().mockResolvedValue(response);
  return { ctx: { alias: "example", zoho: { request } } as unknown as ToolCtx, request };
}
const args = { account: "example", status: "open" as const, max_results: 10 };

describe("Zoho personal tasks", () => {
  it("maps personal tasks and filters locally without inventing list ids", async () => {
    const { ctx, request } = fixture({ tasks: [row, { ...row, id: "124", status: "Completed" }, { ...row, id: "125", status: "Custom" }], paging: {} });
    const result = await listTasks(ctx, { ...args, due_before: "2018-03-29", text: "notes" });
    expect(request).toHaveBeenCalledWith("mail", "GET", "/tasks/me", { query: { from: 0, limit: 100 }, retryOnThrottle: false });
    expect(result.tasks).toHaveLength(1);
    expect(result.tasks[0]).toMatchObject({ id: "123", list_id: "456", due: "2018-03-28", importance: "normal", status: "open" });
    expect(result.tasks[0].notes).toContain("<<<UNTRUSTED_EMAIL_CONTENT");
    expect(result.note).toContain("custom or unrecognised statuses");
  });

  it("reads an empty object as no tasks", async () => {
    const { ctx } = fixture({});
    expect((await listTasks(ctx, args)).tasks).toEqual([]);
    expect((await listTaskLists(ctx)).lists).toEqual([]);
    await expect(getTask(ctx, { account: "example", list_id: "456", task_id: "123" })).rejects.toThrow("did not return the requested task");
  });

  it("accepts no other keyless answer as no tasks", async () => {
    for (const response of [[], "", 0]) {
      const { ctx } = fixture(response);
      await expect(listTasks(ctx, args)).rejects.toThrow("Zoho did not return a task list");
    }
  });

  it("asks for completed tasks by status, which the plain list leaves out", async () => {
    const { ctx, request } = fixture({ tasks: [{ ...row, status: "Completed" }] });
    expect((await listTasks(ctx, { ...args, status: "done" })).tasks).toHaveLength(1);
    expect(request).toHaveBeenCalledWith("mail", "GET", "/tasks/me", { query: { from: 0, limit: 100, status: "completed" }, retryOnThrottle: false });
  });

  it("reads a task by its real task and project IDs", async () => {
    const { ctx, request } = fixture({ tasks: [row] });
    const result = await getTask(ctx, { account: "example", list_id: "456", task_id: "123" });
    expect(result.task.id).toBe("123");
    expect(request).toHaveBeenCalledWith("mail", "GET", "/tasks/me/123");
    await expect(getTask(ctx, { account: "example", list_id: "999", task_id: "123" })).rejects.toThrow("different Zoho project");
    await expect(getTask(ctx, { account: "example", list_id: "456", task_id: "../123" })).rejects.toThrow("Not a valid");
  });

  it("follows short pages by offset, deduplicates and respects its call budget", async () => {
    const { ctx, request } = fixture({ tasks: [row], paging: { nextPage: "/api/tasks/me?from=1&limit=100" } });
    request.mockResolvedValueOnce({ tasks: [row], paging: { nextPage: "/api/tasks/me?from=1&limit=100" } })
      .mockResolvedValueOnce({ tasks: [row, { ...row, id: "124" }], paging: { nextPage: "/api/tasks/me?from=3&limit=100" } });
    ctx.callBudget = 2;
    const result = await listTasks(ctx, args);
    expect(result.more).toBe(true);
    expect(result.tasks.map((t) => t.id)).toEqual(["123", "124"]);
    expect(request).toHaveBeenCalledTimes(2);
    expect(request).toHaveBeenLastCalledWith("mail", "GET", "/tasks/me", { query: { from: 1, limit: 100 }, retryOnThrottle: false });
  });

  it("rejects invalid offsets and project ids and filters projects locally", async () => {
    const { ctx, request } = fixture({ tasks: [row], paging: { nextPage: "/api/tasks/me?from=0&limit=100" } });
    await expect(listTasks(ctx, args)).rejects.toThrow("nonprogressing or inconsistent");
    request.mockResolvedValue({ tasks: [row], paging: { nextPage: "/api/tasks/me?from=100&limit=100" } });
    await expect(listTasks(ctx, args)).rejects.toThrow("nonprogressing or inconsistent");
    await expect(listTasks(ctx, { ...args, list: "../456" })).rejects.toThrow("valid Zoho project ID");
    request.mockResolvedValue({ tasks: [row] });
    expect((await listTasks(ctx, { ...args, list: "999" })).tasks).toEqual([]);
    request.mockResolvedValue({ tasks: [{ ...row, project: {} }] });
    await expect(listTasks(ctx, args)).rejects.toThrow("valid task and project ID");
  });

  it("does not misrepresent missing statuses or invalid dates", async () => {
    const { ctx, request } = fixture({ tasks: [{ ...row, status: undefined }] });
    const result = await listTasks(ctx, args);
    expect(result.tasks).toEqual([]);
    expect(result.note).toContain("missing, custom or unrecognised");
    await expect(getTask(ctx, { account: "example", list_id: "456", task_id: "123" })).rejects.toThrow("missing or unsupported status");
    request.mockResolvedValue({ tasks: [{ ...row, dueDate: "31/02/2024" }] });
    await expect(listTasks(ctx, args)).rejects.toThrow("invalid task due date");
    await expect(getTask(ctx, { account: "example", list_id: "456", task_id: "123" })).rejects.toThrow("invalid task due date");
    request.mockResolvedValue({ tasks: [{ ...row, dueDate: null }] });
    expect((await listTasks(ctx, args)).tasks[0].due).toBeNull();
  });

  it("caps retained matches and never requests the provider's next URL", async () => {
    const { ctx, request } = fixture({ tasks: [row], paging: { nextPage: "https://invalid.example/api/tasks/me?from=1" } });
    request.mockResolvedValueOnce({ tasks: [row], paging: { nextPage: "https://invalid.example/api/tasks/me?from=1" } })
      .mockResolvedValueOnce({ tasks: [{ ...row, id: "124" }, { ...row, id: "125" }] });
    const result = await listTasks(ctx, { ...args, max_results: 1 });
    expect(result.tasks.map((t) => t.id)).toEqual(["123"]);
    expect(result.more).toBe(true);
    expect(request.mock.calls[1][2]).toBe("/tasks/me");
    expect(request.mock.calls[1][3].query.from).toBe(1);
  });

  it("creates a personal task with mapped priority and date", async () => {
    const { ctx, request } = fixture(row);
    const result = await createTask(ctx, { account: "example", title: "Example", due: "2018-03-28", importance: "normal" });
    expect(result.task.id).toBe("123");
    expect(request).toHaveBeenCalledWith("mail", "POST", "/tasks/me", { body: { title: "Example", dueDate: "28/03/2018", priority: "medium" }, once: true });
    await expect(createTask(ctx, { account: "example", title: "Example", list: "456" })).rejects.toThrow("group tasks only");
  });

  it("reports only projects observed on personal tasks, without guessing the default", async () => {
    const { ctx } = fixture({ tasks: [row, { ...row, id: "124" }] });
    expect(await listTaskLists(ctx)).toMatchObject({ partial: true, lists: [{ id: "456", default: null }] });
  });

  it("checks project identity and submits one multi-field update", async () => {
    const { ctx, request } = fixture({ tasks: [row] });
    await expect(completeTask(ctx, { account: "example", list_id: "999", task_id: "123", done: true })).rejects.toThrow("different Zoho project");
    expect(request).toHaveBeenCalledTimes(1);
    request.mockClear();
    request.mockResolvedValueOnce({ tasks: [row] }).mockResolvedValueOnce({}).mockRejectedValueOnce(new Error("refused"));
    await expect(updateTask(ctx, { account: "example", list_id: "456", task_id: "123", title: "New", notes: "New notes" })).rejects.toThrow("could not be read");
    expect(request.mock.calls[1][3]).toEqual({ body: { title: "New", description: "New notes" }, once: true });
    request.mockReset().mockResolvedValueOnce({ tasks: [row] }).mockResolvedValueOnce({ id: "wrong" });
    await expect(deleteTask(ctx, { account: "example", list_id: "456", task_id: "123" })).rejects.toThrow("did not confirm");
    await expect(updateTask(ctx, { account: "example", list_id: "456", task_id: "123", due: "" })).rejects.toThrow("does not document");
  });
});
