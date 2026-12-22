// Every tool whose switch is off, and that no other case has checked, must refuse. The arguments name no real item, so even a broken
// switch could not touch anything but a new item with this run's prefix, which is looked for afterwards and removed.
import { AREA_IDS, inertArgs, WRITES } from "../lib.mjs";
import * as calendar from "./calendar.mjs";
import * as contacts from "./contacts.mjs";
import * as files from "./files.mjs";
import * as mail from "./mail.mjs";
import * as tasks from "./tasks.mjs";

const FINDERS = { mail, calendar, contacts, tasks, files, docs: files, sheets: files, slides: files };

/** How to remove what a probe made if its switch did not hold. */
const UNDO = {
  create_draft: mail.draftUndo,
  reply_draft: mail.draftUndo,
  forward_draft: mail.draftUndo,
  create_event: calendar.eventUndo,
  create_folder: (d) => files.fileUndo(d.file.id),
  upload_file: (d) => files.fileUndo(d.file.id),
  create_document: (d) => files.fileUndo(d.document_id),
  create_workbook: (d) => files.fileUndo(d.workbook_id),
  create_presentation: (d) => files.fileUndo(d.presentation_id),
  create_contact: (d) => contacts.contactUndo(d.contact.id),
  save_suggested_contact: (d) => contacts.contactUndo(d.contact.id),
  create_task: (d) => tasks.taskUndo(d.task),
  create_task_list: (d) => ({ id: d.list.id, tool: "delete_task_list", args: { list_id: d.list.id }, check: (r) => r.deleted === true }),
};
// No tool removes these.
const BY_HAND = { create_label: "label", create_filter: "filter", send_chat_message: "chat_message", reply_chat_message: "chat_message" };

export async function run(t, toolsByArea) {
  for (const area of AREA_IDS) {
    t.area = area;
    const off = (toolsByArea[area] ?? []).filter((tool) => t.isOff(tool) && t.run.tools.has(tool) && !t.run.report.has(tool, t.index, area));
    if (!off.length) continue;
    for (const tool of off) {
      const args = inertArgs(tool, t.run.tools.get(tool).inputSchema, { alias: t.alias, address: t.address, prefix: t.prefix });
      // No search of this runner lists task lists.
      await t.refused(tool, args, { undo: UNDO[tool], kind: BY_HAND[tool] ?? (UNDO[tool] ? tool : undefined), findable: !!UNDO[tool] && tool !== "create_task_list" });
    }
    if (!FINDERS[area] || !off.some((tool) => WRITES[tool]?.name)) continue;
    const { found } = await t.purge(await FINDERS[area].find(t), (name) => name.startsWith(`${t.prefix} gate`), "cleanup");
    if (found) t.note("gate_check", "fail", "side_effect");
  }
}
