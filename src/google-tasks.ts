// Google handlers for the task tools (rows in tasks-tools.ts), written against the Tasks API.
// Every function maps Tasks API resources to the one Task shape and sends requests through GoogleApiClient (google-api.ts).
// Whether a tool may run at all is decided in hub.ts; this file only does the work.
//
// What Google Tasks does not keep: a time of day on a due date, reminders, importance, and a link to an email.
// A tool that is given one of those still does the rest, and the result's `note` says what was left out.

import { GoogleApiError, type GoogleApiClient } from "./google-api";
import type {
  CompleteTaskArgs,
  CreateTaskArgs,
  CreateTaskListArgs,
  DeleteTaskArgs,
  DeleteTaskListArgs,
  GetTaskArgs,
  ListTaskListsArgs,
  ListTasksArgs,
  RenameTaskListArgs,
  Task,
  TaskDeleteResult,
  TaskList,
  TaskListDeleteResult,
  TaskListResult,
  TaskListsResult,
  TaskResult,
  TasksResult,
  UpdateTaskArgs,
  UpdateTaskResult,
} from "./tasks-tools";
import { ToolError, untrusted } from "./tool-common";
import { boundedTaskList } from "./tasks-tools";
import type { ToolCtx } from "./tools";

/** The Tasks API host. A constant, never built from request input. */
export const GOOGLE_TASKS_HOST = "https://tasks.googleapis.com";

// Google's own alias for the account's default list, usable wherever a list id goes.
const DEFAULT_LIST = "@default";
const LISTS = "/tasks/v1/users/@me/lists";
// One page holds up to 100 lists or tasks; five pages is far past what an account has, and bounds the calls one tool can make.
const PAGE_SIZE = 100;
const MAX_PAGES = 5;

interface GTask {
  id?: string;
  title?: string;
  notes?: string;
  status?: "needsAction" | "completed";
  // RFC 3339. Google keeps the date only and returns it as midnight UTC.
  due?: string;
  parent?: string;
  updated?: string;
  selfLink?: string;
  links?: { type?: string; link?: string }[];
  deleted?: boolean;
}
interface GList {
  id?: string;
  title?: string;
}
interface Listing {
  id: string;
  name: string | null;
}

const clientOf = (ctx: ToolCtx): GoogleApiClient => {
  if (!ctx.google) throw new ToolError("Google tasks are not available for this account");
  return ctx.google;
};

function explain(e: GoogleApiError): string {
  if (e.status === 403 && /accessNotConfigured|SERVICE_DISABLED/i.test(`${e.reason ?? ""} ${e.message}`)) return "Google refused the request: the Tasks API is not enabled in the Google project this server uses";
  if (e.status === 403) return "Google refused the request: this account has not granted the tasks permission. Add the account again with Tasks ticked";
  if (e.status === 404) return "Google could not find that task or task list";
  if (e.status === 429) return "Google is rate limiting task requests. Try again shortly";
  return `Google tasks error ${e.status}: ${e.message}`;
}

async function call<T = any>(g: GoogleApiClient, method: string, path: string, opts: { query?: Record<string, string | number | undefined>; body?: unknown } = {}): Promise<T> {
  try {
    return await g.request<T>(method, path, { ...opts, host: GOOGLE_TASKS_HOST });
  } catch (e) {
    if (e instanceof GoogleApiError) throw new ToolError(explain(e));
    throw e;
  }
}

/** One path segment for a list or task id, percent-encoded. The tool schemas already refuse anything else; this keeps the file safe on its own. */
function segment(id: string): string {
  if (!/^[A-Za-z0-9_=+/-]{1,512}$/.test(id)) throw new ToolError(`Not a valid id: ${id}`);
  return encodeURIComponent(id);
}

const dateOf = (rfc3339: string | undefined) => (rfc3339 && /^\d{4}-\d{2}-\d{2}/.test(rfc3339) ? rfc3339.slice(0, 10) : null);
const midnightUtc = (date: string) => `${date}T00:00:00.000Z`;

function toTask(ctx: ToolCtx, t: GTask, list: Listing): Task {
  const id = t.id ?? "";
  return {
    id,
    account: ctx.alias,
    list_id: list.id,
    list_name: list.name === null ? null : untrusted(ctx.alias, "task_list", list.name),
    title: untrusted(ctx.alias, "task_title", t.title ?? ""),
    notes: t.notes?.trim() ? untrusted(ctx.alias, id, t.notes) : null,
    status: t.status === "completed" ? "done" : "open",
    due: dateOf(t.due),
    due_time: null,
    reminder: null,
    importance: null,
    parent_id: t.parent ?? null,
    recurrence: null,
    link: t.links?.find((l) => l.link)?.link ?? null,
    updated: t.updated ?? null,
  };
}

/** Says what the arguments asked for that Google Tasks cannot keep. */
function droppedNote(a: { due_time?: string; reminder?: string; importance?: string; link_message_id?: string }): string | undefined {
  const parts = [
    a.due_time !== undefined && "a due time (Google Tasks keeps the date only)",
    a.reminder !== undefined && "a reminder (Google Tasks has none)",
    a.importance !== undefined && "importance (Google Tasks has none)",
    a.link_message_id !== undefined && "the link to the email (Google Tasks cannot hold one)",
  ].filter(Boolean);
  return parts.length ? `Not kept by Google Tasks: ${parts.join("; ")}. The rest was done.` : undefined;
}

/** A list by id, or the account's default list with "@default". */
async function getList(g: GoogleApiClient, ref: string): Promise<{ id: string; name: string }> {
  const l = await call<GList>(g, "GET", `${LISTS}/${ref}`);
  if (!l.id) throw new ToolError("Google did not return the task list");
  return { id: l.id, name: l.title ?? "" };
}

const withNote = <T extends object>(r: T, note: string | undefined): T & { note?: string } => (note ? { ...r, note } : r);

export async function listTaskLists(ctx: ToolCtx, _a: ListTaskListsArgs): Promise<TaskListsResult> {
  const g = clientOf(ctx);
  const lists: TaskList[] = [];
  let pageToken: string | undefined;
  for (let page = 0; page < MAX_PAGES; page++) {
    const res = await call<{ items?: GList[]; nextPageToken?: string }>(g, "GET", LISTS, { query: { maxResults: PAGE_SIZE, pageToken } });
    for (const l of res.items ?? []) if (l.id) lists.push({ id: l.id, name: l.title ?? "", default: false });
    pageToken = res.nextPageToken;
    if (!pageToken) break;
  }
  // Google's list of lists does not say which is the default, so it is asked for by its alias.
  const def = await getList(g, DEFAULT_LIST);
  for (const l of lists) l.default = l.id === def.id;
  return { account: ctx.alias, lists: lists.map((list) => ({ ...list, name: untrusted(ctx.alias, "task_list", list.name) })) };
}

export async function listTasks(ctx: ToolCtx, a: ListTasksArgs): Promise<TasksResult> {
  const g = clientOf(ctx);
  const done = a.status === "done";
  const text = a.text?.toLowerCase();

  // With a list named (one account, so the extra call is affordable) the list is read first, for its name and so a bad id fails clearly.
  // Without one, the default list is asked for by alias in a single call, and its id is read from the first task's selfLink.
  let listing: Listing | undefined;
  if (a.list !== undefined) listing = await getList(g, segment(a.list));
  const ref = listing ? segment(listing.id) : DEFAULT_LIST;

  const keep = (t: GTask) => {
    if ((t.status === "completed") !== done) return false;
    const due = dateOf(t.due);
    if (a.due_before !== undefined && !(due && due < a.due_before)) return false;
    if (a.due_after !== undefined && !(due && due > a.due_after)) return false;
    return !text || `${t.title ?? ""}\n${t.notes ?? ""}`.toLowerCase().includes(text);
  };

  const found: GTask[] = [];
  let pageToken: string | undefined;
  // Without a text filter, and for open tasks, Google has already done the filtering, so ask for no more than is wanted.
  const pageSize = done || text ? PAGE_SIZE : a.max_results;
  // Under account "all" fitBudget lowers the page count; stopping early leaves pageToken set, so the result says `more`.
  const maxPages = Math.min(MAX_PAGES, a.pages ?? MAX_PAGES);
  for (let page = 0; page < maxPages; page++) {
    const res = await call<{ items?: GTask[]; nextPageToken?: string }>(g, "GET", `/tasks/v1/lists/${ref}/tasks`, {
      query: {
        maxResults: pageSize,
        // Tasks completed in Google's own apps are "hidden" and only show with showHidden.
        showCompleted: done ? "true" : "false",
        showHidden: done ? "true" : "false",
        // Whether these bounds include the day itself is not documented. They are only a narrowing; keep() applies the exact rule.
        dueMin: a.due_after !== undefined ? midnightUtc(a.due_after) : undefined,
        dueMax: a.due_before !== undefined ? midnightUtc(a.due_before) : undefined,
        pageToken,
      },
    });
    for (const t of res.items ?? []) if (t.id && keep(t)) found.push(t);
    pageToken = res.nextPageToken;
    if (found.length >= a.max_results || !pageToken) break;
  }

  if (!listing && found.length) {
    const fromLink = /\/lists\/([^/]+)\/tasks\//.exec(found[0].selfLink ?? "")?.[1];
    listing = fromLink ? { id: decodeURIComponent(fromLink), name: null } : await getList(g, DEFAULT_LIST);
  }
  const more = found.length > a.max_results || !!pageToken;
  const tasks = found.slice(0, a.max_results).map((t) => toTask(ctx, t, listing!));
  return boundedTaskList({ account: ctx.alias, tasks, ...(more ? { more } : {}) });
}

// Google still answers for a deleted task, marked deleted, so it is read before it is shown or changed.
async function liveTask(g: GoogleApiClient, path: string): Promise<GTask> {
  const t = await call<GTask>(g, "GET", path);
  if (t.deleted) throw new ToolError("That task has been deleted");
  return t;
}

export async function getTask(ctx: ToolCtx, a: GetTaskArgs): Promise<TaskResult> {
  const g = clientOf(ctx);
  const list = await getList(g, segment(a.list_id));
  const t = await liveTask(g, `/tasks/v1/lists/${segment(list.id)}/tasks/${segment(a.task_id)}`);
  return { account: ctx.alias, task: toTask(ctx, t, list) };
}

export async function createTask(ctx: ToolCtx, a: CreateTaskArgs): Promise<TaskResult> {
  const g = clientOf(ctx);
  const list = await getList(g, a.list !== undefined ? segment(a.list) : DEFAULT_LIST);
  const body: GTask = { title: a.title };
  if (a.notes) body.notes = a.notes;
  if (a.due) body.due = midnightUtc(a.due);
  const t = await call<GTask>(g, "POST", `/tasks/v1/lists/${segment(list.id)}/tasks`, { query: { parent: a.parent_id }, body });
  return withNote({ account: ctx.alias, task: toTask(ctx, t, list) }, droppedNote(a));
}

export async function updateTask(ctx: ToolCtx, a: UpdateTaskArgs): Promise<UpdateTaskResult> {
  // null removes a field in a PATCH. A title cannot be cleared, and the schema already refuses an empty one.
  const body: Record<string, unknown> = {};
  if (a.title !== undefined) body.title = a.title;
  if (a.notes !== undefined) body.notes = a.notes === "" ? null : a.notes;
  if (a.due !== undefined) body.due = a.due === "" ? null : midnightUtc(a.due);
  const note = droppedNote(a);
  // An edit grant alone must never turn an unsupported edit into a read.
  if (!Object.keys(body).length) return { account: ctx.alias, unchanged: true, note: `${note ?? ""} Nothing was changed.`.trim() };
  const g = clientOf(ctx);
  const list = await getList(g, segment(a.list_id));
  const path = `/tasks/v1/lists/${segment(list.id)}/tasks/${segment(a.task_id)}`;
  await liveTask(g, path);
  const t = await call<GTask>(g, "PATCH", path, { body });
  return withNote({ account: ctx.alias, task: toTask(ctx, t, list) }, note);
}

export async function completeTask(ctx: ToolCtx, a: CompleteTaskArgs): Promise<TaskResult> {
  const g = clientOf(ctx);
  const list = await getList(g, segment(a.list_id));
  // Opening a task again also drops its completion date.
  const body = a.done ? { status: "completed" } : { status: "needsAction", completed: null };
  const path = `/tasks/v1/lists/${segment(list.id)}/tasks/${segment(a.task_id)}`;
  await liveTask(g, path);
  const t = await call<GTask>(g, "PATCH", path, { body });
  return { account: ctx.alias, task: toTask(ctx, t, list) };
}

export async function createTaskList(ctx: ToolCtx, a: CreateTaskListArgs): Promise<TaskListResult> {
  const l = await call<GList>(clientOf(ctx), "POST", LISTS, { body: { title: a.name } });
  if (!l.id) throw new ToolError("Google did not return the new task list");
  return { account: ctx.alias, list: { id: l.id, name: untrusted(ctx.alias, "task_list", l.title ?? a.name), default: false } };
}

export async function renameTaskList(ctx: ToolCtx, a: RenameTaskListArgs): Promise<TaskListResult> {
  const g = clientOf(ctx);
  const l = await call<GList>(g, "PATCH", `${LISTS}/${segment(a.list_id)}`, { body: { title: a.name } });
  const def = await getList(g, DEFAULT_LIST);
  return { account: ctx.alias, list: { id: a.list_id, name: untrusted(ctx.alias, "task_list", l.title ?? a.name), default: a.list_id === def.id } };
}

export async function deleteTask(ctx: ToolCtx, a: DeleteTaskArgs): Promise<TaskDeleteResult> {
  const g = clientOf(ctx);
  const path = `/tasks/v1/lists/${segment(a.list_id)}/tasks/${segment(a.task_id)}`;
  await liveTask(g, path);
  await call(g, "DELETE", path);
  return { account: ctx.alias, list_id: a.list_id, task_id: a.task_id, deleted: true };
}

export async function deleteTaskList(ctx: ToolCtx, a: DeleteTaskListArgs): Promise<TaskListDeleteResult> {
  const g = clientOf(ctx);
  const seg = segment(a.list_id);
  // The account's default list is looked up by alias and refused before anything is deleted.
  const target = await getList(g, seg);
  const def = await getList(g, DEFAULT_LIST);
  if (target.id === def.id) throw new ToolError("That is the account's default task list, and it cannot be deleted");
  await call(g, "DELETE", `${LISTS}/${seg}`);
  return { account: ctx.alias, list_id: a.list_id, deleted: true };
}
