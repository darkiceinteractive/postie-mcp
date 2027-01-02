import { PREFIX, unwrap, words } from "../lib.mjs";

export const area = "tasks";
export const tools = ["list_task_lists", "list_tasks", "create_task", "get_task", "update_task", "complete_task", "delete_task", "create_task_list", "rename_task_list", "delete_task_list"];

export const taskUndo = (task) => ({ id: task.id, tool: "delete_task", args: { list_id: task.list_id, task_id: task.id }, check: (r) => r.deleted === true });
export const listUndo = (list) => ({ id: list.id, tool: "delete_task_list", args: { list_id: list.id }, check: (r) => r.deleted === true });

// Not words(): it drops <...>, which would make a person's own item look as if it started with the prefix.
const plain = (text) => unwrap(text).trim();

export async function find(t) {
  const found = [];
  if (t.can("list_tasks") && t.can("delete_task")) {
    for (const status of ["open", "done"]) {
      const page = await t.step("list_tasks", { status, text: PREFIX.slice(0, -1), max_results: 100 }, { cleanup: true, quiet: true, step: "find" });
      found.push(...(page?.tasks ?? []).map((task) => ({ ...taskUndo(task), name: plain(task.title) })));
    }
  }
  if (t.can("list_task_lists") && t.can("delete_task_list")) {
    const page = await t.step("list_task_lists", {}, { cleanup: true, quiet: true, step: "find" });
    found.push(...(page?.lists ?? []).map((list) => ({ ...listUndo(list), name: plain(list.name) })));
  }
  return found.filter((i) => i.name.startsWith(PREFIX));
}

async function task(t) {
  if (!t.can("create_task")) return;
  // Deleting a task is off by default. Without it every run would leave one behind.
  if (!t.can("delete_task")) return t.note("create_task", "skipped", "no_cleanup");
  let title = `${t.prefix} task`;
  const right = (status) => (d) => words(d.task.title) === title && d.task.status === status;
  const made = await t.step("create_task", { title, notes: "Made by the live tests." }, { undo: (d) => taskUndo(d.task), check: right("open") });
  if (!made) return;
  const target = taskUndo(made.task).args;
  await t.step("get_task", target, { tries: 3, check: right("open") });
  await t.step("list_tasks", { status: "open", text: title, max_results: 100 }, { tries: 4, check: (d) => d.tasks.some((x) => x.id === made.task.id), step: "after_create" });
  const changed = `${t.prefix} task changed`, notes = "Changed by the live tests.";
  const noted = (d) => d.task.status === "open" && words(d.task.title) === changed && words(d.task.notes) === notes;
  if (await t.step("update_task", { ...target, title: changed, notes }, { check: noted })) {
    title = changed;
    await t.step("get_task", target, { tries: 3, check: noted, step: "after_update" });
  }
  const completed = await t.step("complete_task", target, { check: right("done") });
  if (completed) await t.step("get_task", target, { tries: 3, check: right("done"), step: "after_complete" });
  if (t.provider !== "zoho") {
    if (await t.undo(made.task.id)) await t.gone("get_task", target);
    return;
  }
  // Zoho moves a deleted task to Trash and still reads it there by id, so only the list can show that it went.
  const listed = { status: completed ? "done" : "open", text: title, max_results: 100 };
  const has = (d) => d.tasks.some((x) => x.id === made.task.id);
  const before = await t.step("list_tasks", listed, { tries: 4, check: has, step: "before_delete" });
  if ((await t.undo(made.task.id)) && before) {
    await t.step("list_tasks", listed, { tries: 4, check: (d) => !has(d), step: "gone" });
    t.note("get_task", "skipped", "deleted_task_still_readable", 0, "gone");
  }
}

async function taskList(t) {
  if (!t.can("create_task_list")) return;
  if (!t.can("delete_task_list")) {
    for (const tool of ["create_task_list", "rename_task_list"]) if (t.can(tool)) t.note(tool, "skipped", "no_cleanup");
    return;
  }
  const name = `${t.prefix} list`, renamed = `${t.prefix} list renamed`;
  const made = await t.step("create_task_list", { name }, { undo: (d) => listUndo(d.list), check: (d) => plain(d.list.name) === name });
  if (!made) return;
  const id = made.list.id;
  const shown = (want) => (d) => d.lists.some((l) => l.id === id && plain(l.name) === want);
  let current = name;
  if (await t.step("rename_task_list", { list_id: id, name: renamed }, { check: (d) => plain(d.list.name) === renamed })) current = renamed;
  await t.step("list_task_lists", {}, { tries: 4, check: shown(current), step: "after_create" });
  if (await t.undo(id)) await t.step("list_task_lists", {}, { tries: 4, check: (d) => !d.lists.some((l) => l.id === id), step: "gone" });
}

export async function run(t) {
  await t.step("list_task_lists", {}, { check: (d) => Array.isArray(d.lists) });
  await t.step("list_tasks", { max_results: 5 }, { check: (d) => Array.isArray(d.tasks) });
  await task(t);
  await taskList(t);
}
