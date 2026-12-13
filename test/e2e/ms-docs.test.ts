import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { microsoftJourney } from "./microsoft";

const requests: string[] = [];
const route = http.get("https://graph.test/v1.0/me/drive/items/*", ({ request }) => {
  const path = new URL(request.url).pathname; requests.push(path);
  if (path.endsWith("/content")) return new HttpResponse("pdf");
  return HttpResponse.json({ id: "doc-1", name: "Example.docx", eTag: "rev1", file: { mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } });
});

microsoftJourney("docs", async ({ call, deny, account }) => {
  requests.length = 0;
  const doc = { account, document_id: "doc-1" };
  expect(await call("get_document", doc)).toMatchObject({ document_id: "doc-1", title: "Example.docx", revision: "rev1" });
  expect(await call("export_document", { ...doc, format: "pdf" })).toMatchObject({ format: "pdf", bytes: 3, base64: "cGRm" });
  expect(requests.some(p => p.endsWith("/content"))).toBe(true);
  const before = requests.length;
  for (const [name, args] of [
    ["read_document", doc], ["create_document", { account, title: "New" }],
    ["append_document_text", { ...doc, text: "x" }],
    ["replace_document_text", { ...doc, match: "x", replacement: "y", revision: "rev1", expected_count: 1 }],
  ] as const) expect(await deny(name, args)).toMatch(/not available/i);
  expect(requests).toHaveLength(before);
}, () => registerGoogleArea(route));
