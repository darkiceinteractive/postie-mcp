import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { microsoftJourney } from "./microsoft";

const requests: string[] = [];
const word = "UEsDBBQAAAAIAOlxjV1ZxCtQewAAAKMAAAARAAAAd29yZC9kb2N1bWVudC54bWxFzrEOAiEMBuBXITc42ouDAyKzr4GAd5dQ2hQu6NsL5+DyNf2bP6lpOpDfMeaq3phy0e0+rbWyBih+jejKmTjmfnuRoKt9lQUaSWAhH0vZ8oIJLvN8BXRbnqxp+knhMyYPZFDtI6ZE6uSQb6rXUzAw4qEc8uGvCv+37BdQSwECFAMUAAAACADpcY1dWcQrUHsAAACjAAAAEQAAAAAAAAAAAAAAgAEAAAAAd29yZC9kb2N1bWVudC54bWxQSwUGAAAAAAEAAQA/AAAAqgAAAAAA";
const payload = Uint8Array.from(atob(word), c => c.charCodeAt(0));
const route = http.get("https://graph.test/v1.0/me/drive/items/*", ({ request }) => {
  const url = new URL(request.url), path = url.pathname; requests.push(path);
  if (path.endsWith("/content")) return url.searchParams.get("format") === "pdf" ? new HttpResponse("pdf") : new HttpResponse(payload);
  return HttpResponse.json({ id: "doc-1", name: "Example.docx", eTag: "rev1", file: { mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } });
});
const session = http.post(/^https:\/\/graph\.test\/v1\.0\/me\/drive\/root:\/.*:\/createUploadSession$/, async ({ request }) => {
  expect(await request.json()).toMatchObject({ item: { "@microsoft.graph.conflictBehavior": "fail" } });
  return HttpResponse.json({ uploadUrl: "https://upload.test/word" });
});
const upload = http.put("https://upload.test/word", async ({ request }) => {
  expect(request.headers.get("authorization")).toBeNull();
  expect((await request.arrayBuffer()).byteLength).toBeGreaterThan(0);
  return HttpResponse.json({ id: "created-doc", name: "New.docx" }, { status: 201 });
});

microsoftJourney("docs", async ({ call, deny, account }) => {
  requests.length = 0;
  const doc = { account, document_id: "doc-1" };
  expect(await call("get_document", doc)).toMatchObject({ document_id: "doc-1", title: "Example.docx", revision: "rev1" });
  expect(await call("export_document", { ...doc, format: "pdf" })).toMatchObject({ format: "pdf", bytes: 3, base64: "cGRm" });
  expect(await call("read_document", doc)).toMatchObject({ document_id: "doc-1", text: expect.stringContaining("Hello & world") });
  expect(await call("export_document", { ...doc, format: "text" })).toMatchObject({ format: "text", text: expect.stringContaining("Hello & world") });
  expect(await call("create_document", { account, title: "New" })).toMatchObject({ document_id: "created-doc", created: 1 });
  expect(requests.some(p => p.endsWith("/content"))).toBe(true);
  const before = requests.length;
  for (const [name, args] of [
    ["append_document_text", { ...doc, text: "x" }],
    ["replace_document_text", { ...doc, match: "x", replacement: "y", revision: "rev1", expected_count: 1 }],
  ] as const) expect(await deny(name, args)).toMatch(/not available/i);
  expect(requests).toHaveLength(before);
}, () => registerGoogleArea(route, session, upload));
