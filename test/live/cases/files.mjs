import { PREFIX, words } from "../lib.mjs";

export const area = "files";
export const tools = ["list_folder", "upload_file", "read_file", "rename_file", "get_file", "share_file", "trash_file"];

/** Documents, workbooks and presentations are files too, so every office case is undone this way. */
export const fileUndo = (id) => ({ id, tool: "trash_file", args: { file_id: id }, check: (r) => r.trashed === true });

/** Files with the runner's prefix, by search and in the top folder, where every case puts them. A new file may be missing from search. */
export async function find(t) {
  if (!t.can("trash_file")) return [];
  const search = await t.step("search_files", { query: PREFIX.slice(0, -1), max_results: 50 }, { cleanup: true, quiet: true, step: "find" });
  const top = await t.step("list_folder", { max_results: 100 }, { cleanup: true, quiet: true, step: "find" });
  const found = new Map([...(search?.files ?? []), ...(top?.files ?? [])].map((f) => [f.id, f]));
  return [...found.values()].filter((f) => f.name.startsWith(PREFIX)).map((f) => ({ ...fileUndo(f.id), name: f.name }));
}

async function share(t, id, name) {
  const guest = t.peers.find((p) => p !== t && p.provider === t.provider && p.address !== t.address);
  if (t.isOff("share_file")) {
    const to = (guest ?? t.other)?.address;
    const args = { file_id: id, with: [to ?? t.address], role: "reader", notify: false };
    const unshared = async () => !to || !t.can("get_file") || (await t.attempt("get_file", { file_id: id }, { check: (d) => !d.file.sharing.some((s) => s.who.toLowerCase() === to) })).ok;
    return t.refused("share_file", args, { verify: unshared, kind: "share", name });
  }
  if (!t.can("share_file")) return;
  // A provider may refuse or email an address it has no account for, so only an account of the same provider will do.
  if (!guest) return t.note("share_file", "skipped", "no_same_provider_account");
  if (await t.step("share_file", { file_id: id, with: [guest.address], role: "reader", notify: false }, { check: (d) => d.role === "reader" })) {
    await t.step("get_file", { file_id: id }, { tries: 3, check: (d) => d.file.sharing.some((s) => s.who.toLowerCase() === guest.address), step: "after_share" });
  }
}

export async function run(t) {
  await t.step("list_folder", { max_results: 10 }, { check: (d) => Array.isArray(d.files) });
  if (!t.can("upload_file")) return;
  if (!t.can("trash_file")) return t.note("upload_file", "skipped", "no_cleanup");
  const name = `${t.prefix} file.txt`, renamed = `${t.prefix} renamed.txt`, content = "A small test file made by the live tests.";
  const made = await t.step("upload_file", { name, content, mime_type: "text/plain" }, { undo: (d) => fileUndo(d.file.id), check: (d) => d.file.name === name });
  if (!made) return;
  const id = made.file.id;
  await t.step("read_file", { file_id: id, as_text: true }, { tries: 4, check: (d) => words(d.text) === content });
  let current = name;
  if (await t.step("rename_file", { file_id: id, name: renamed }, { check: (d) => d.file.name === renamed })) {
    current = renamed;
    await t.step("get_file", { file_id: id }, { tries: 3, check: (d) => d.file.name === renamed });
  }
  await share(t, id, current);
  if (await t.undo(id)) await t.step("list_folder", { max_results: 100 }, { tries: 4, check: (d) => !d.files.some((f) => f.id === id), step: "gone" });
}
