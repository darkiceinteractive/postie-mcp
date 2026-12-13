import { expect } from "vitest";
import { msDriveItem, msFake } from "../fake-microsoft";
import { officeTemplate } from "../../src/office-templates";
import { microsoftJourney } from "./microsoft";

const compressed = Uint8Array.from(atob("UEsDBBQAAAAIAOlxjV1ZxCtQewAAAKMAAAARAAAAd29yZC9kb2N1bWVudC54bWxFzrEOAiEMBuBXITc42ouDAyKzr4GAd5dQ2hQu6NsL5+DyNf2bP6lpOpDfMeaq3phy0e0+rbWyBih+jejKmTjmfnuRoKt9lQUaSWAhH0vZ8oIJLvN8BXRbnqxp+knhMyYPZFDtI6ZE6uSQb6rXUzAw4qEc8uGvCv+37BdQSwECFAMUAAAACADpcY1dWcQrUHsAAACjAAAAEQAAAAAAAAAAAAAAgAEAAAAAd29yZC9kb2N1bWVudC54bWxQSwUGAAAAAAEAAQA/AAAAqgAAAAAA"), c => c.charCodeAt(0));

microsoftJourney("docs", async ({ call, deny, account, email }) => {
  const doc = { account, document_id: "doc-1" };
  msFake.drives[email] = [msDriveItem({ id: "doc-1", name: "Example.docx", bytes: officeTemplate("word"), mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" })];
  const binary = { account, document_id: "compressed" };
  msFake.drives[email].push(msDriveItem({ id: binary.document_id, name: "Original.docx", bytes: compressed, mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
  expect((await call("read_document", binary)).text).toContain("Hello & world");
  expect((await call("export_document", { ...binary, format: "text" })).text).toContain("Hello & world");
  expect(await call("export_document", { ...binary, format: "pdf" })).toMatchObject({ format: "pdf", bytes: 3, base64: "cGRm" });
  const meta = await call("get_document", doc);
  expect(meta).toMatchObject({ document_id: "doc-1", title: "Example.docx", revision: '"rev-1"' });
  expect(await call("read_document", doc)).toMatchObject({ document_id: "doc-1" });
  expect(await call("export_document", { ...doc, format: "text" })).toMatchObject({ format: "text" });
  expect(await call("create_document", { account, title: "New" })).toMatchObject({ created: 1 });
  const appended = await call("append_document_text", { ...doc, text: "Hello world" });
  expect(appended.revision).toBeTruthy();
  expect(appended.revision).not.toBe(meta.revision);
  expect((await call("read_document", doc)).text).toContain("Hello world");
  const uploadsBefore = msFake.calls.filter(c => c.kind === "upload").length;
  expect(await deny("replace_document_text", { ...doc, match: "world", replacement: "there", revision: meta.revision, expected_count: 1 })).toMatch(/revision|changed/i);
  expect(msFake.calls.filter(c => c.kind === "upload")).toHaveLength(uploadsBefore);
  const replaced = await call("replace_document_text", { ...doc, match: "world", replacement: "there", revision: appended.revision, expected_count: 1 });
  expect(replaced).toMatchObject({ replaced: 1, revision: expect.any(String) });
  const read = await call("read_document", doc);
  expect(read.text).toContain("Hello there");
  expect(read.text).not.toContain("Hello world");
  const sessions = msFake.calls.filter(c => c.path === "drive/items/doc-1/createUploadSession");
  expect(sessions.map(c => c.ifMatch)).toEqual([meta.revision, appended.revision]);
  expect(msFake.calls.filter(c => c.kind === "upload").every(c => !c.authorization)).toBe(true);
});
