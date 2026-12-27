// Microsoft To Do (Graph /me/todo) versions of the task tools. Each is wired to its row in tasks-tools.ts as `outlook`.
// Whether a tool may run is decided in hub.ts. Titles, notes and list names go through untrusted().
// To Do keeps a due date as a UTC midnight timestamp. A due time is kept in the account's own zone (mailbox settings).
import type { GraphClient } from "./graph";
import { GraphError } from "./graph";
import { ToolError, untrusted } from "./tool-common";
import { boundedTaskList } from "./tasks-tools";
import { WINDOWS_ZONES } from "./windows-zones";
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
  TaskImportance,
  TaskList,
  TaskListDeleteResult,
  TaskListResult,
  TaskListsResult,
  TaskResult,
  TasksResult,
  UpdateTaskArgs,
} from "./tasks-tools";
import type { ToolCtx } from "./tools";

type GDateTime = { dateTime?: string | null; timeZone?: string | null } | null;
type GRecurrence = {
  pattern?: { type?: string; interval?: number; daysOfWeek?: string[]; dayOfMonth?: number; index?: string };
  range?: { type?: string; endDate?: string; numberOfOccurrences?: number };
};
type GLinked = { webUrl?: string | null };
type GTask = {
  id: string;
  title?: string | null;
  body?: { content?: string | null; contentType?: string | null } | null;
  status?: string;
  importance?: string;
  isReminderOn?: boolean;
  dueDateTime?: GDateTime;
  reminderDateTime?: GDateTime;
  recurrence?: GRecurrence | null;
  linkedResources?: GLinked[];
  lastModifiedDateTime?: string;
};
type GList = { id: string; displayName?: string | null; wellknownListName?: string };
type Page<T> = { value?: T[]; "@odata.nextLink"?: string };

const enc = encodeURIComponent;
// With a due, text or reminder filter Postie does the filtering, so it reads one full page and trims it.
const PAGE = 100;

// The handlers here run only for Microsoft accounts, where hub.ts sets ctx.graph.
const graph = (ctx: ToolCtx): GraphClient => {
  if (!ctx.graph) throw new ToolError("This tool needs a Microsoft account");
  return ctx.graph;
};

async function found<T>(p: Promise<T>): Promise<T> {
  try {
    return await p;
  } catch (e) {
    // To Do answers 400, not 404, for a task that is not in the list, for example once it is deleted.
    const gone = e instanceof GraphError && (e.status === 404 || (e.status === 400 && /does not contain a Task with given Id/i.test(e.message)));
    if (gone) throw new ToolError("No such task or task list in this account.");
    throw e;
  }
}

// ---- mapping

const clean = (s: string | null | undefined) => (s && s.trim() ? s.trim() : null);

function noteText(b: GTask["body"]): string | null {
  if (!b?.content) return null;
  if (b.contentType?.toLowerCase() !== "html") return clean(b.content);
  const text = b.content
    .replace(/<(br|\/p|\/div)\s*\/?>/gi, "\n")
    .replace(/<[^>]*>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&amp;/g, "&");
  return clean(text);
}

// "2026-12-20T09:30:00.0000000" -> the date and the time. Midnight is how a date-only due is stored, so it counts as no time.
function dueParts(d: GDateTime | undefined): { due: string | null; time: string | null } {
  const m = /^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2})/.exec(d?.dateTime ?? "");
  if (!m) return { due: null, time: null };
  return { due: m[1], time: m[2] === "00:00" ? null : m[2] };
}

// How To Do answers for a date with no time.
const isDateOnly = (d: GDateTime | undefined) => d?.timeZone === "UTC" && /T00:00(?::00(?:\.0+)?)?$/.test(d.dateTime ?? "");

// Only for Intl: Graph is sent the name it gave.
const zoneName = (name: string) => WINDOWS_ZONES.get(name) ?? name;
const UNKNOWN_ZONE = "Some task dates and times are left blank because the account's time zone was not available. Check them in Microsoft To Do.";

function localStamp(d: GDateTime | undefined, target: string | undefined, notes: Set<string>, dateOnly = false): GDateTime | undefined {
  if (!d?.dateTime) return d;
  const source = d.timeZone;
  if (dateOnly && isDateOnly(d)) return d;
  if (source && target && source === target) return d;
  try {
    if (!source || !target) throw new Error();
    const parts = /^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d)(?::(\d\d))?/.exec(d.dateTime);
    if (!parts) throw new Error();
    const desired = Date.UTC(+parts[1], +parts[2] - 1, +parts[3], +parts[4], +parts[5], +(parts[6] ?? 0));
    const format = (zone: string, instant: number) => {
      const values = new Intl.DateTimeFormat("en-GB", { timeZone: zoneName(zone), year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit", hourCycle: "h23" }).formatToParts(instant);
      const get = (type: string) => Number(values.find((v) => v.type === type)?.value);
      return Date.UTC(get("year"), get("month") - 1, get("day"), get("hour"), get("minute"), get("second"));
    };
    let instant = desired;
    for (let i = 0; i < 3; i++) instant += desired - format(source, instant);
    const local = new Date(format(target, instant)).toISOString().slice(0, 19);
    return { dateTime: local, timeZone: target };
  } catch {
    // Shown as returned, a UTC time would read as another hour or another day.
    notes.add(UNKNOWN_ZONE);
    return null;
  }
}

function localTask(task: GTask, zone: string | undefined, notes: Set<string>, timedDue = false): GTask {
  return { ...task, dueDateTime: localStamp(task.dueDateTime, zone, notes, !timedDue), reminderDateTime: task.isReminderOn ? localStamp(task.reminderDateTime, zone, notes) : null };
}

const TIME_DROPPED = "The due time was not kept: Microsoft To Do saved only the date for this account.";
const TIME_UNSURE = "The due time may not have been kept: Microsoft To Do gave the answer it also gives when it saves only the date. Check the task there.";

const timeMoved = (saved: string, sent: string) => `Microsoft To Do saved ${saved} as the due time, not ${sent}. This happens when the clocks go forward and skip the time that was given.`;

/** A task just written with a due time (`sent`), as it was saved. Some accounts keep the date and drop the time, which comes back as midnight UTC. */
function savedTask(task: GTask, sent: { dateTime: string; timeZone: string }, notes: Set<string>): GTask {
  const local = localTask(task, sent.timeZone, notes, true);
  if (task.dueDateTime && !local.dueDateTime) return local;
  if (local.dueDateTime?.dateTime?.slice(0, 16) !== sent.dateTime.slice(0, 16)) {
    const shown = localTask(task, sent.timeZone, notes);
    const { time } = dueParts(shown.dueDateTime);
    notes.add(time ? timeMoved(time, sent.dateTime.slice(11, 16)) : TIME_DROPPED);
    return shown;
  }
  // In some zones the time that was sent is midnight UTC on the same date. Midnight itself is shown as no time, so there is nothing to say about it.
  if (isDateOnly(task.dueDateTime) && dueParts(task.dueDateTime).due === dueParts(sent).due && dueParts(sent).time) notes.add(TIME_UNSURE);
  return local;
}

const needsZone = (t: GTask) => !!(t.reminderDateTime?.dateTime && t.isReminderOn) || !!(t.dueDateTime?.dateTime && !isDateOnly(t.dueDateTime));

function recurrenceOf(r: GRecurrence | null | undefined): string | null {
  const p = r?.pattern;
  if (!p?.type) return null;
  const n = p.interval ?? 1;
  const every = (unit: string) => (n === 1 ? `every ${unit}` : `every ${n} ${unit}s`);
  const days = (p.daysOfWeek ?? []).join(", ");
  let text: string;
  switch (p.type) {
    case "daily":
      text = every("day");
      break;
    case "weekly":
      text = every("week") + (days ? ` on ${days}` : "");
      break;
    case "absoluteMonthly":
      text = every("month") + (p.dayOfMonth ? ` on day ${p.dayOfMonth}` : "");
      break;
    case "relativeMonthly":
      text = every("month") + (days ? ` on the ${p.index ?? "first"} ${days}` : "");
      break;
    case "absoluteYearly":
    case "relativeYearly":
      text = every("year");
      break;
    default:
      return null;
  }
  const range = r?.range;
  if (range?.type === "endDate" && range.endDate) text += ` until ${range.endDate}`;
  else if (range?.type === "numbered" && range.numberOfOccurrences) text += `, ${range.numberOfOccurrences} times`;
  return text;
}

function toTask(alias: string, list: TaskList, g: GTask, link?: string | null): Task {
  const notes = noteText(g.body);
  const { due, time } = dueParts(g.dueDateTime);
  const reminder = g.isReminderOn ? /^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2})/.exec(g.reminderDateTime?.dateTime ?? "")?.[1] : undefined;
  const importance = g.importance === "low" || g.importance === "normal" || g.importance === "high" ? (g.importance as TaskImportance) : null;
  return {
    id: g.id,
    account: alias,
    list_id: list.id,
    list_name: untrusted(alias, "task_list", list.name),
    title: untrusted(alias, "task_title", g.title ?? ""),
    notes: notes ? untrusted(alias, g.id, notes) : null,
    status: g.status === "completed" ? "done" : "open",
    due,
    due_time: due ? time : null,
    reminder: reminder ?? null,
    importance,
    parent_id: null,
    recurrence: recurrenceOf(g.recurrence),
    link: link !== undefined ? link : (g.linkedResources?.find((l) => clean(l.webUrl))?.webUrl ?? null),
    updated: g.lastModifiedDateTime ?? null,
  };
}

const toList = (g: GList): TaskList => ({ id: g.id, name: g.displayName ?? "", default: g.wellknownListName === "defaultList" });

// ---- lookups

const taskPath = (listId: string, taskId?: string) => `todo/lists/${enc(listId)}/tasks${taskId ? `/${enc(taskId)}` : ""}`;

async function allLists(g: GraphClient, maxPages = 5, budget?: { left: number }, stopAtDefault = false): Promise<{ lists: TaskList[]; more: boolean }> {
  const lists: TaskList[] = [];
  // To Do lists refuse $select with 400 "Invalid request" (seen on a personal account), so none is sent.
  let path = `todo/lists?$top=${PAGE}`;
  for (let page = 0; page < maxPages && (!budget || budget.left > 1); page++) {
    if (budget) budget.left--;
    const res = await g.request<Page<GList>>("GET", path, { retryOnThrottle: !budget });
    lists.push(...(res.value ?? []).map(toList));
    if (!res["@odata.nextLink"] || (stopAtDefault && lists.some((list) => list.default))) return { lists, more: false };
    const next = new URL(res["@odata.nextLink"]);
    if (next.pathname !== "/v1.0/me/todo/lists") throw new ToolError("Microsoft returned an invalid task list page.");
    path = `${next.pathname.slice("/v1.0/me/".length)}${next.search}`;
  }
  return { lists, more: true };
}

async function oneList(g: GraphClient, id: string): Promise<TaskList> {
  return toList(await found(g.request<GList>("GET", `todo/lists/${enc(id)}`)));
}

async function readTask(g: GraphClient, listId: string, taskId: string): Promise<GTask> {
  return found(g.request<GTask>("GET", taskPath(listId, taskId), { query: { $expand: "linkedResources" }, textBody: true }));
}

// The account's time zone, as a Windows zone name Graph accepts. Needed only to store a due time or reminder.
async function zoneOf(g: GraphClient, budget?: { left: number }): Promise<string> {
  try {
    if (budget) budget.left--;
    const res = await g.request<{ value?: string }>("GET", "mailboxSettings/timeZone", { retryOnThrottle: !budget });
    if (res.value) return res.value;
  } catch (e) {
    if (!(e instanceof GraphError)) throw e;
  }
  throw new ToolError("Could not read this account's time zone, so no time was set. Give a date only, or try again.");
}

async function readZone(g: GraphClient, tasks: GTask[], budget?: { left: number }): Promise<string | undefined> {
  if (!tasks.some(needsZone) || (budget && budget.left < 1)) return undefined;
  try { return await zoneOf(g, budget); } catch (e) { if (e instanceof ToolError) return undefined; throw e; }
}

const dueStamp = (date: string, time: string | null, zone: string) => ({ dateTime: `${date}T${time ?? "00:00"}:00`, timeZone: zone });
const reminderStamp = (at: string, zone: string) => ({ dateTime: `${at}:00`, timeZone: zone });

// ---- reading

export async function listTaskLists(ctx: ToolCtx, _a: ListTaskListsArgs): Promise<TaskListsResult> {
  return { account: ctx.alias, lists: (await allLists(graph(ctx))).lists.map((list) => ({ ...list, name: untrusted(ctx.alias, "task_list", list.name) })) };
}

export async function listTasks(ctx: ToolCtx, a: ListTasksArgs): Promise<TasksResult> {
  const g = graph(ctx);
  const budget = a.pages === undefined ? undefined : { left: a.pages + 1 };
  const foundLists = a.list ? undefined : await allLists(g, 5, budget, true);
  const list = a.list ? await oneList(g, a.list) : foundLists?.lists.find((l) => l.default);
  if (!list) throw new ToolError(foundLists?.more ? "The default task list was not found within the request limit; search this account by name or give a list id from list_task_lists." : a.list ? "No such task list in this account." : "This account has no default task list; give a list id from list_task_lists.");

  const narrowed = !!(a.due_before || a.due_after || a.text);
  if (budget) budget.left--;
  const res = await found(
    g.request<Page<GTask>>("GET", taskPath(list.id), {
      query: { $filter: a.status === "done" ? "status eq 'completed'" : "status ne 'completed'", $top: narrowed ? PAGE : a.max_results, $expand: "linkedResources" },
      textBody: true,
      retryOnThrottle: !budget,
    }),
  );

  const notes = new Set<string>();
  const raw = res.value ?? [];
  // Only a list across all accounts has a request budget that can run out before the zone is read.
  const outOfBudget = !!budget && budget.left < 1;
  const zone = await readZone(g, raw, budget);
  const text = a.text?.toLowerCase();
  const kept = raw.map((t) => {
    const dueNotes = new Set<string>();
    const dueDateTime = localStamp(t.dueDateTime, zone, dueNotes, true);
    if (dueNotes.size && (a.due_before || a.due_after)) {
      throw new ToolError(`Cannot filter by due date without the account's time zone. ${outOfBudget ? "Try this account on its own." : "Check due dates in Microsoft To Do."}`);
    }
    for (const note of dueNotes) notes.add(note);
    return { ...t, dueDateTime, reminderDateTime: t.isReminderOn ? localStamp(t.reminderDateTime, zone, notes) : null };
  }).filter((t) => {
    const { due } = dueParts(t.dueDateTime);
    if ((a.due_before || a.due_after) && !due) return false;
    if (a.due_before && !(due! < a.due_before)) return false;
    if (a.due_after && !(due! > a.due_after)) return false;
    if (text && !`${t.title ?? ""}\n${noteText(t.body) ?? ""}`.toLowerCase().includes(text)) return false;
    return true;
  });
  if (outOfBudget && notes.size) notes.add("Ask for this account on its own to include them.");
  // Soonest due first, tasks with no date last.
  kept.sort((x, y) => (dueParts(x.dueDateTime).due ?? "9999-99-99").localeCompare(dueParts(y.dueDateTime).due ?? "9999-99-99"));
  const tasks = kept.slice(0, a.max_results).map((t) => toTask(ctx.alias, list, t));
  return boundedTaskList({ account: ctx.alias, tasks, ...(res["@odata.nextLink"] || kept.length > a.max_results ? { more: true } : {}), ...(notes.size ? { note: [...notes].join(" ") } : {}) });
}

export async function getTask(ctx: ToolCtx, a: GetTaskArgs): Promise<TaskResult> {
  const g = graph(ctx);
  const [task, list] = await Promise.all([readTask(g, a.list_id, a.task_id), oneList(g, a.list_id)]);
  const notes = new Set<string>();
  const local = localTask(task, await readZone(g, [task]), notes);
  return { account: ctx.alias, task: toTask(ctx.alias, list, local), ...(notes.size ? { note: [...notes].join(" ") } : {}) };
}

// ---- writing

// The email's web link, for the task's linked resource. A missing message refuses the call; a missing mail permission
// only skips the link, so the task is still made.
async function messageLink(g: GraphClient, id: string): Promise<{ resource?: Record<string, string>; note?: string }> {
  try {
    const m = await g.request<{ webLink?: string; subject?: string }>("GET", `messages/${encodeURIComponent(id)}`, { query: { $select: "webLink,subject" } });
    if (!m.webLink) return { note: "link_message_id was not linked: Microsoft gave no web link for that message." };
    return { resource: { webUrl: m.webLink, applicationName: "Outlook", displayName: clean(m.subject) ?? "Email", externalId: id } };
  } catch (e) {
    if (e instanceof GraphError && e.status === 404) throw new ToolError("No such message in this account, so nothing was created.");
    // hub.ts refuses this read when reading mail was switched off meanwhile. When it is the whole call that was stopped, the next request is refused too.
    if (e instanceof ToolError) return { note: e.message };
    if (e instanceof GraphError && e.status === 403) return { note: "link_message_id was not linked: this account has not given permission to read that message." };
    throw e;
  }
}

export async function createTask(ctx: ToolCtx, a: CreateTaskArgs): Promise<TaskResult> {
  const g = graph(ctx);
  const list = a.list ? await oneList(g, a.list) : (await allLists(g, 5, undefined, true)).lists.find((l) => l.default);
  if (!list) throw new ToolError(a.list ? "No such task list in this account." : "This account has no default task list; give a list id from list_task_lists.");

  const notes: string[] = [];
  if (a.parent_id) notes.push("parent_id was ignored: Microsoft To Do has no subtasks.");
  const link = a.link_message_id ? await messageLink(g, a.link_message_id) : {};
  if (link.note) notes.push(link.note);

  const zone = a.due_time || a.reminder ? await zoneOf(g) : "UTC";
  const body: Record<string, unknown> = { title: a.title };
  if (a.notes) body.body = { content: a.notes, contentType: "text" };
  if (a.due) body.dueDateTime = dueStamp(a.due, a.due_time ?? null, a.due_time ? zone : "UTC");
  if (a.reminder) Object.assign(body, { isReminderOn: true, reminderDateTime: reminderStamp(a.reminder, zone) });
  if (a.importance) body.importance = a.importance;
  if (link.resource) body.linkedResources = [link.resource];

  const made = await found(g.request<GTask>("POST", taskPath(list.id), { body, textBody: true }));
  const timeNotes = new Set<string>();
  const local = a.due && a.due_time ? savedTask(made, dueStamp(a.due, a.due_time, zone), timeNotes) : localTask(made, zone, timeNotes);
  notes.push(...timeNotes);
  return { account: ctx.alias, task: toTask(ctx.alias, list, local, link.resource?.webUrl ?? null), ...(notes.length ? { note: notes.join(" ") } : {}) };
}

export async function updateTask(ctx: ToolCtx, a: UpdateTaskArgs): Promise<TaskResult> {
  const g = graph(ctx);
  const body: Record<string, unknown> = {};
  if (a.title !== undefined) body.title = a.title;
  if (a.notes !== undefined) body.body = { content: a.notes, contentType: "text" };
  if (a.importance !== undefined) body.importance = a.importance;

  const zone = a.due_time || (a.reminder !== undefined && a.reminder !== "") ? await zoneOf(g) : "UTC";
  if (a.due === "") body.dueDateTime = null;
  else if (a.due !== undefined) {
    if (a.due_time) body.dueDateTime = dueStamp(a.due, a.due_time, zone);
    else {
      // A new date alone keeps the time the task already has.
      const now = await readTask(g, a.list_id, a.task_id);
      const currentZone = await readZone(g, [now]);
      const local = localTask(now, currentZone, new Set());
      if (now.dueDateTime && !local.dueDateTime) throw new ToolError("Could not work out this task's current due time in the account's time zone, so nothing was changed. Give due_time with the date, or change it in Microsoft To Do.");
      const kept = dueParts(local.dueDateTime).time;
      body.dueDateTime = kept ? dueStamp(a.due, kept, currentZone || now.dueDateTime?.timeZone || "UTC") : dueStamp(a.due, null, "UTC");
    }
  }
  if (a.reminder === "") body.isReminderOn = false;
  else if (a.reminder !== undefined) Object.assign(body, { isReminderOn: true, reminderDateTime: reminderStamp(a.reminder, zone) });

  await found(g.request("PATCH", taskPath(a.list_id, a.task_id), { body }));
  const [task, list] = await Promise.all([readTask(g, a.list_id, a.task_id), oneList(g, a.list_id)]);
  const notes = new Set<string>();
  const local = a.due && a.due_time ? savedTask(task, dueStamp(a.due, a.due_time, zone), notes) : localTask(task, await readZone(g, [task]), notes);
  return { account: ctx.alias, task: toTask(ctx.alias, list, local), ...(notes.size ? { note: [...notes].join(" ") } : {}) };
}

export async function completeTask(ctx: ToolCtx, a: CompleteTaskArgs): Promise<TaskResult> {
  const g = graph(ctx);
  await found(g.request("PATCH", taskPath(a.list_id, a.task_id), { body: { status: a.done ? "completed" : "notStarted" } }));
  const [task, list] = await Promise.all([readTask(g, a.list_id, a.task_id), oneList(g, a.list_id)]);
  const notes = new Set<string>();
  const local = localTask(task, await readZone(g, [task]), notes);
  return { account: ctx.alias, task: toTask(ctx.alias, list, local), ...(notes.size ? { note: [...notes].join(" ") } : {}) };
}

export async function deleteTask(ctx: ToolCtx, a: DeleteTaskArgs): Promise<TaskDeleteResult> {
  await found(graph(ctx).request("DELETE", taskPath(a.list_id, a.task_id)));
  return { account: ctx.alias, list_id: a.list_id, task_id: a.task_id, deleted: true };
}

export async function createTaskList(ctx: ToolCtx, a: CreateTaskListArgs): Promise<TaskListResult> {
  const made = await graph(ctx).request<GList>("POST", "todo/lists", { body: { displayName: a.name } });
  const list = toList(made);
  return { account: ctx.alias, list: { ...list, name: untrusted(ctx.alias, "task_list", list.name) } };
}

export async function renameTaskList(ctx: ToolCtx, a: RenameTaskListArgs): Promise<TaskListResult> {
  const made = await found(graph(ctx).request<GList>("PATCH", `todo/lists/${enc(a.list_id)}`, { body: { displayName: a.name } }));
  const list = toList(made);
  return { account: ctx.alias, list: { ...list, name: untrusted(ctx.alias, "task_list", list.name) } };
}

export async function deleteTaskList(ctx: ToolCtx, a: DeleteTaskListArgs): Promise<TaskListDeleteResult> {
  const g = graph(ctx);
  if ((await oneList(g, a.list_id)).default) throw new ToolError("The account's default task list cannot be deleted.");
  await found(g.request("DELETE", `todo/lists/${enc(a.list_id)}`));
  return { account: ctx.alias, list_id: a.list_id, deleted: true };
}
