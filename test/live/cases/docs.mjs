import { words } from "../lib.mjs";
import { fileUndo } from "./files.mjs";

export const area = "docs";
export const tools = ["create_document", "read_document"];

export const documentUndo = (d) => fileUndo(d.document_id);

export async function run(t) {
  if (!t.can("create_document")) return;
  if (!t.can("trash_file")) return t.note("create_document", "skipped", "no_cleanup");
  const text = "First line of the test document.\nSecond line of the test document.";
  const made = await t.step("create_document", { title: `${t.prefix} document`, text }, { undo: documentUndo, check: (d) => !!d.document_id });
  if (!made) return;
  await t.step("read_document", { document_id: made.document_id }, { tries: 4, check: (d) => words(d.text) === words(text) });
  await t.undo(made.document_id);
}
