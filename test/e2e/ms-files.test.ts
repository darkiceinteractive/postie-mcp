import { expect } from "vitest";
import { msFake } from "../fake-microsoft";
import { microsoftJourney } from "./microsoft";

microsoftJourney("files", async ({ call, account, email }) => {
  const folder_id = (await call("create_folder", { account, name: "Projects" })).file.id;
  const file_id = (await call("upload_file", { account, name: "notes.txt", content: "Project notes" })).file.id;
  expect((await call("list_folder", { account })).files).toEqual(expect.arrayContaining([expect.objectContaining({ id: file_id }), expect.objectContaining({ id: folder_id })]));
  expect((await call("search_files", { account, query: "notes" })).files).toEqual(expect.arrayContaining([expect.objectContaining({ id: file_id })]));
  expect((await call("get_file", { account, file_id })).file.name).toBe("notes.txt");
  expect((await call("read_file", { account, file_id, as_text: true })).text).toContain("Project notes");
  await call("rename_file", { account, file_id, name: "plan.txt" });
  await call("move_file", { account, file_id, folder_id });
  expect((await call("get_file", { account, file_id })).file).toMatchObject({ name: "plan.txt", parent_id: folder_id });
  expect((await call("share_file", { account, file_id, with: ["reader@example.test"] })).shared_with).toEqual(["reader@example.test"]);
  expect((await call("get_file", { account, file_id })).file.sharing).toEqual(expect.arrayContaining([expect.objectContaining({ who: "reader@example.test" })]));
  expect((await call("trash_file", { account, file_id })).trashed).toBe(true);
  expect(msFake.drives[email].find((f) => f.id === file_id)?.trashed).toBe(true);
});
