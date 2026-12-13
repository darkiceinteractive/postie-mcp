import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";
import { boundedTaskList, type GetTaskArgs, type ListTasksArgs, type Task, type TaskResult, type TasksResult } from "./tasks-tools";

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
  if (!Array.isArray(response.tasks) || response.tasks.some((t) => !t || typeof t !== "object" || Array.isArray(t))) throw new ToolError("Zoho did not return a task list.");
  return response.tasks as ZTask[];
}

export async function listTasks(ctx: ToolCtx, a: ListTasksArgs): Promise<TasksResult> {
  if (a.list !== undefined) throw new ToolError("Zoho project filtering is not available. Leave out list to read personal tasks.");
  const z = client(ctx);
  const found: Task[] = [];
  let more = false, custom = false, overflow = false, offset = 0;
  const seen = new Set<string>();
  const maxPages = Math.min(5, Math.max(0, Math.floor(a.pages ?? 5)), Math.max(0, Math.floor(ctx.callBudget ?? 5)));
  if (!maxPages) throw new ToolError("The request budget does not allow a Zoho task read.");
  for (let page = 0; page < maxPages; page++) {
    const res = await z.request<Response>("mail", "GET", "/tasks/me", { query: { from: offset, limit: 100 }, retryOnThrottle: false });
    const tasks = tasksIn(res);
    if (tasks.length > 100) throw new ToolError("Zoho returned more tasks than requested.");
    for (const row of tasks) {
      if (!taskStatus(row.status)) { custom = true; continue; }
      const task = taskOf(ctx, row);
      if (seen.has(task.id)) continue;
      seen.add(task.id);
      if (task.status !== a.status) continue;
      if (a.due_before && !(task.due && task.due < a.due_before)) continue;
      if (a.due_after && !(task.due && task.due > a.due_after)) continue;
      if (a.text && !`${string(row.title) ?? ""}\n${string(row.description) ?? ""}`.toLowerCase().includes(a.text.toLowerCase())) continue;
      if (found.length === a.max_results) { overflow = true; break; }
      found.push(task);
    }
    const next = nextOffset(res.paging?.nextPage, offset, tasks.length);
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
