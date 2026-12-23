import { words } from "../lib.mjs";
import { fileUndo } from "./files.mjs";

export const area = "docs";
export const tools = ["create_document", "get_document", "read_document", "append_document_text", "export_document"];

export const documentUndo = (d) => fileUndo(d.document_id);

export async function run(t) {
  if (!t.can("create_document")) return;
  if (!t.can("trash_file")) return t.note("create_document", "skipped", "no_cleanup");
  const text = "First line of the test document.\nSecond line of the test document.";
  const made = await t.step("create_document", { title: `${t.prefix} document`, text }, { undo: documentUndo, check: (d) => !!d.document_id });
  if (!made) return;
  const target = { document_id: made.document_id };
  await t.step("get_document", target, { tries: 4, check: (d) => d.document_id === made.document_id && words(d.title).startsWith(t.prefix) });
  await t.step("read_document", target, { tries: 4, check: (d) => words(d.text) === words(text) });
  let now = text;
  // The leading newline starts a paragraph where the provider adds the text straight after the last one.
  const more = "\nThird line, appended.";
  if (await t.step("append_document_text", { ...target, text: more }, { check: (d) => d.document_id === made.document_id })) {
    now += more;
    await t.step("read_document", target, { tries: 4, check: (d) => words(d.text) === words(now), step: "after_append" });
  }
  await t.step("export_document", { ...target, format: "text" }, { tries: 3, check: (d) => words(d.text) === words(now) });
  await t.undo(made.document_id);
}
