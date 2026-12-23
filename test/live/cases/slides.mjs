import { words } from "../lib.mjs";
import { fileUndo } from "./files.mjs";

export const area = "slides";
export const tools = ["create_presentation", "get_presentation", "append_slide", "read_slides", "export_presentation"];

export async function run(t) {
  if (!t.can("create_presentation")) return;
  if (!t.can("trash_file")) return t.note("create_presentation", "skipped", "no_cleanup");
  const made = await t.step("create_presentation", { title: `${t.prefix} presentation` }, { undo: (d) => fileUndo(d.presentation_id), check: (d) => !!d.presentation_id });
  if (!made) return;
  const target = { presentation_id: made.presentation_id };
  await t.step("get_presentation", target, { tries: 4, check: (d) => words(d.title).startsWith(t.prefix) });
  // A new presentation has no text of its own, so a slide is added to have something to read back.
  const text = "Text on the test slide";
  const added = await t.step("append_slide", { ...target, title: "Test slide", text }, { check: (d) => !!d.slide_id });
  await t.step("read_slides", target, { tries: 4, check: (d) => Array.isArray(d.slides) && (!added || d.slides.some((s) => words(s.text).includes(text))) });
  // "%PDF" in base64.
  await t.step("export_presentation", { ...target, format: "pdf" }, { tries: 3, check: (d) => d.base64.startsWith("JVBER") });
  await t.undo(made.presentation_id);
}
