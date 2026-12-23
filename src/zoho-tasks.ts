import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";
import { boundedTaskList, type GetTaskArgs, type ListTasksArgs, type Task, type TaskResult, type TasksResult, type CreateTaskArgs, type UpdateTaskArgs, type CompleteTaskArgs, type DeleteTaskArgs, type TaskDeleteResult } from "./tasks-tools";

type ZTask = {
  id?: unknown; title?: unknown; description?: unknown; status?: unknown; dueDate?: unknown;
  priority?: unknown; modifiedTime?: unknown; project?: { id?: unknown; name?: unknown };
};
type Response = { tasks?: unknown; paging?: { nextPage?: unknown } };
const NOTE = "Zoho personal tasks only. The list_id field contains the Zoho project ID. Group tasks are excluded.";
const string = (x: unknown): string | null => typeof x === "string" && x.trim() ? x : null;
const validId = (x: unknown): x is string => typeof x === "string" && /^\d{1,128}$/.test(x);
const taskStatus = (s: unknown): "open" | "done" | null => {
  if (typeof s !== "string") return null;
  if (s.toLowerCase() === "in progress") return "open";
  if (s.toLowerCase() === "completed") return "done";
  return null;
};
const dateOf = (date: unknown): string | null => {
  if (typeof date !== "string") return null;
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(date);
  if (!m) return null;
  const iso = `${m[3]}-${m[2]}-${m[1]}`;
  const parsed = new Date(`${iso}T00:00:00Z`);
  return Number.isFinite(parsed.getTime()) && parsed.toISOString().slice(0, 10) === iso ? iso : null;
};
const client = (ctx: ToolCtx) => {
  if (!ctx.zoho) throw new ToolError("This tool needs a Zoho account");
  return ctx.zoho;
};

function taskOf(ctx: ToolCtx, t: ZTask): Task {
  if (!validId(t.id) || !validId(t.project?.id)) throw new ToolError("Zoho did not return a valid task and project ID.");
  const status = taskStatus(t.status);
  if (!status) throw new ToolError("Zoho returned a task with a missing or unsupported status.");
  const title = string(t.title) ?? "";
  const notes = string(t.description);
  const projectName = string(t.project?.name);
  const priority = string(t.priority)?.toLowerCase();
  const updated = string(t.modifiedTime);
  const due = dateOf(t.dueDate);
  if (t.dueDate !== undefined && t.dueDate !== null && t.dueDate !== "" && !due) throw new ToolError("Zoho returned an invalid task due date.");
  return {
    id: t.id, account: ctx.alias, list_id: t.project.id,
    list_name: projectName ? untrusted(ctx.alias, "task_list", projectName) : null,
    title: untrusted(ctx.alias, "task_title", title), notes: notes ? untrusted(ctx.alias, t.id, notes) : null,
    status, due, due_time: null, reminder: null,
    importance: priority === "low" || priority === "high" ? priority : priority === "normal" || priority === "medium" ? "normal" : null,
    parent_id: null, recurrence: null, link: null,
    updated: updated && Number.isFinite(Date.parse(updated)) ? updated : null,
  };
}

function nextOffset(next: unknown, current: number, count: number): number | null {
  if (next === undefined || next === null || next === "") return null;
  if (typeof next !== "string") throw new ToolError("Zoho returned invalid task pagination.");
  let url: URL;
  try { url = new URL(next, "https://example.invalid"); } catch { throw new ToolError("Zoho returned invalid task pagination."); }
  const offsets = url.searchParams.getAll("from");
  if (url.pathname !== "/api/tasks/me" || offsets.length !== 1 || !/^\d+$/.test(offsets[0])) throw new ToolError("Zoho returned invalid task pagination.");
  const offset = Number(offsets[0]);
  if (!Number.isSafeInteger(offset) || count === 0 || offset !== current + count) throw new ToolError("Zoho returned nonprogressing or inconsistent task pagination.");
  return offset;
}

function tasksIn(response: Response): ZTask[] {
  // With no task to show, Zoho sends an empty object and no tasks key.
  if (Object.prototype.toString.call(response) === "[object Object]" && Object.keys(response).length === 0) return [];
  if (!Array.isArray(response.tasks) || response.tasks.some((t) => !t || typeof t !== "object" || Array.isArray(t))) throw new ToolError("Zoho did not return a task list.");
  return response.tasks as ZTask[];
}

// The plain list holds only tasks in progress; completed ones have to be asked for.
async function pageOfTasks(ctx: ToolCtx, offset: number, status?: "completed") {
  const result = await client(ctx).request<Response>("mail", "GET", "/tasks/me", { query: { from: offset, limit: 100, status }, retryOnThrottle: false });
  const rows = tasksIn(result);
  if (rows.length > 100) throw new ToolError("Zoho returned more tasks than requested.");
  return { rows, next: nextOffset(result.paging?.nextPage, offset, rows.length) };
}

export async function listTaskLists(ctx: ToolCtx) {
  const projects = new Map<string, string>();
  let offset: number | null = 0;
  const maxPages = Math.min(5, ctx.callBudget ?? 5);
  if (maxPages < 1) throw new ToolError("Not enough requests available to discover projects.");
  for (let i = 0; i < maxPages && offset !== null; i++) {
    const page = await pageOfTasks(ctx, offset);
    for (const { project } of page.rows) {
      if (!validId(project?.id)) throw new ToolError("Zoho did not return a valid project ID.");
      if (projects.size === 100 && !projects.has(project.id)) break;
      projects.set(project.id, untrusted(ctx.alias, "task_list", (string(project.name) ?? "").slice(0, 256)));
    }
    offset = page.next;
    if (projects.size === 100) break;
  }
  return { account: ctx.alias, lists: Array.from(projects, ([id, name]) => ({ id, name, default: null })),
    partial: true, ...(offset !== null || projects.size === 100 ? { truncated: true } : {}),
    note: "Projects discovered on personal tasks only. Empty projects, group projects and the default list cannot be identified." };
}

export async function listTasks(ctx: ToolCtx, a: ListTasksArgs): Promise<TasksResult> {
  if (a.list !== undefined && !validId(a.list)) throw new ToolError("Not a valid Zoho project ID.");
  const found: Task[] = [];
  let more = false, custom = false, overflow = false, offset = 0;
  const seen = new Set<string>();
  const maxPages = Math.min(5, Math.max(0, Math.floor(a.pages ?? 5)), Math.max(0, Math.floor(ctx.callBudget ?? 5)));
  if (!maxPages) throw new ToolError("The request budget does not allow a Zoho task read.");
  for (let page = 0; page < maxPages; page++) {
    const { rows: tasks, next } = await pageOfTasks(ctx, offset, a.status === "done" ? "completed" : undefined);
    for (const row of tasks) {
      if (!taskStatus(row.status)) { custom = true; continue; }
      const task = taskOf(ctx, row);
      if (a.list && task.list_id !== a.list) continue;
      if (seen.has(task.id)) continue;
      seen.add(task.id);
      if (task.status !== a.status) continue;
      if (a.due_before && !(task.due && task.due < a.due_before)) continue;
      if (a.due_after && !(task.due && task.due > a.due_after)) continue;
      if (a.text && !`${string(row.title) ?? ""}\n${string(row.description) ?? ""}`.toLowerCase().includes(a.text.toLowerCase())) continue;
      if (found.length === a.max_results) { overflow = true; break; }
      found.push(task);
    }
    more = next !== null;
    if (!more || overflow) break;
    offset = next!;
  }
  return boundedTaskList({ account: ctx.alias, tasks: found, ...(more || overflow ? { more: true } : {}),
    note: `${NOTE}${custom ? " Tasks with missing, custom or unrecognised statuses were omitted." : ""}` });
}

export async function getTask(ctx: ToolCtx, a: GetTaskArgs): Promise<TaskResult> {
  if (!validId(a.task_id) || !validId(a.list_id)) throw new ToolError("Not a valid Zoho task or project ID.");
  const res = await client(ctx).request<Response>("mail", "GET", `/tasks/me/${encodeURIComponent(a.task_id)}`);
  const rows = tasksIn(res);
  if (rows.length !== 1 || rows[0].id !== a.task_id) throw new ToolError("Zoho did not return the requested task.");
  const task = taskOf(ctx, rows[0]);
  if (task.list_id !== a.list_id) throw new ToolError("That task belongs to a different Zoho project.");
  return { account: ctx.alias, task, note: NOTE };
}

const zohoDate = (date: string): string => {
  const [year, month, day] = date.split("-");
  const iso = `${year}-${month}-${day}`;
  const parsed = new Date(`${iso}T00:00:00Z`);
  if (!Number.isFinite(parsed.getTime()) || parsed.toISOString().slice(0, 10) !== iso) throw new ToolError("Not a valid task due date.");
  return `${day}/${month}/${year}`;
};

export async function createTask(ctx: ToolCtx, a: CreateTaskArgs): Promise<TaskResult> {
  if (a.list !== undefined) throw new ToolError("Zoho documents project selection for group tasks only. Leave out list for a personal task.");
  if (a.reminder !== undefined || a.due_time !== undefined) throw new ToolError("Zoho reminders require an offset time; the account-local time provided here cannot be converted safely.");
  if (a.parent_id !== undefined && !validId(a.parent_id)) throw new ToolError("Not a valid Zoho parent task ID.");
  const message = a.link_message_id?.match(/^(?:\d{1,128}_)?(\d{1,128})$/)?.[1];
  if (a.link_message_id !== undefined && !message) throw new ToolError("Not a valid Zoho message ID.");
  const body = { title: a.title, ...(a.notes !== undefined ? { description: a.notes } : {}),
    ...(a.due ? { dueDate: zohoDate(a.due) } : {}), ...(a.importance ? { priority: a.importance === "normal" ? "medium" : a.importance } : {}),
    ...(a.parent_id ? { parentTaskId: a.parent_id } : {}), ...(message ? { messageId: message, accountId: client(ctx).accountId } : {}) };
  const result = await client(ctx).request<ZTask>("mail", "POST", "/tasks/me", { body, once: true });
  try { return { account: ctx.alias, task: taskOf(ctx, result), note: NOTE }; }
  catch { throw new ToolError("Zoho did not confirm the created task details. Check the task list before trying again."); }
}

export async function updateTask(ctx: ToolCtx, a: UpdateTaskArgs): Promise<TaskResult> {
  if (a.due === "" || a.reminder === "") throw new ToolError("Zoho does not document how to clear a task due date or reminder.");
  if (a.reminder !== undefined || a.due_time !== undefined) throw new ToolError("Zoho reminders require an offset time; the account-local time provided here cannot be converted safely.");
  const changes = {
    ...(a.title !== undefined ? { title: a.title } : {}),
    ...(a.notes !== undefined ? { description: a.notes } : {}),
    ...(a.due ? { dueDate: zohoDate(a.due) } : {}),
    ...(a.importance ? { priority: a.importance === "normal" ? "medium" : a.importance } : {}),
  };
  await getTask(ctx, a);
  await client(ctx).request("mail", "PUT", `/tasks/me/${a.task_id}`, { body: changes, once: true });
  try { return await getTask(ctx, a); }
  catch { throw new ToolError("Zoho accepted the task changes, but the updated task could not be read. Check it before trying again."); }
}

export async function completeTask(ctx: ToolCtx, a: CompleteTaskArgs): Promise<TaskResult> {
  await getTask(ctx, a);
  await client(ctx).request("mail", "PUT", `/tasks/me/${a.task_id}`, { body: { status: a.done ? "completed" : "inprogress" }, once: true });
  try { return await getTask(ctx, a); }
  catch { throw new ToolError("Zoho accepted the status change, but the updated task could not be read. Check it before trying again."); }
}

export async function deleteTask(ctx: ToolCtx, a: DeleteTaskArgs): Promise<TaskDeleteResult> {
  await getTask(ctx, a);
  const result = await client(ctx).request<{ id?: unknown }>("mail", "DELETE", `/tasks/me/${a.task_id}`, { once: true });
  if (result.id !== a.task_id) throw new ToolError("Zoho did not confirm the requested task deletion. Check the task before trying again.");
  return { account: ctx.alias, list_id: a.list_id, task_id: a.task_id, deleted: true };
}
