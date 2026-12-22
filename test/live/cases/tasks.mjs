import { PREFIX, unwrap, words } from "../lib.mjs";

export const area = "tasks";
export const tools = ["create_task", "get_task", "complete_task", "delete_task"];

export const taskUndo = (task) => ({ id: task.id, tool: "delete_task", args: { list_id: task.list_id, task_id: task.id }, check: (r) => r.deleted === true });

export async function find(t) {
  if (!t.can("list_tasks") || !t.can("delete_task")) return [];
  const found = [];
  for (const status of ["open", "done"]) {
    const page = await t.step("list_tasks", { status, text: PREFIX.slice(0, -1), max_results: 100 }, { cleanup: true, quiet: true, step: "find" });
    found.push(...(page?.tasks ?? []));
  }
  // Not words(): it drops <...>, which would make a person's own task look as if it started with the prefix.
  return found.map((task) => ({ ...taskUndo(task), name: unwrap(task.title).trim() })).filter((i) => i.name.startsWith(PREFIX));
}

export async function run(t) {
  if (!t.can("create_task")) return;
  // Deleting a task is off by default. Without it every run would leave one behind.
  if (!t.can("delete_task")) return t.note("create_task", "skipped", "no_cleanup");
  const title = `${t.prefix} task`;
  const right = (status) => (d) => words(d.task.title) === title && d.task.status === status;
  const made = await t.step("create_task", { title, notes: "Made by the live tests." }, { undo: (d) => taskUndo(d.task), check: right("open") });
  if (!made) return;
  const target = taskUndo(made.task).args;
  await t.step("get_task", target, { tries: 3, check: right("open") });
  if (await t.step("complete_task", target, { check: right("done") })) await t.step("get_task", target, { tries: 3, check: right("done"), step: "after_complete" });
  if (await t.undo(made.task.id)) await t.gone("get_task", target);
}
