import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { journey } from "./connector";

let content = "One match. Second match.\n";
let revision = "rev-1";
const requests: any[] = [];
const route = http.all("https://gapi.test/*", async ({ request }) => {
  const url = new URL(request.url);
  if (url.pathname.endsWith("/export")) return new HttpResponse(content);
  if (url.pathname.startsWith("/drive/v3/files/")) return HttpResponse.json({ mimeType: "application/vnd.google-apps.document" });
  if (request.method === "POST") {
    const body: any = await request.json(); requests.push(body);
    if (url.pathname === "/v1/documents") return HttpResponse.json({ documentId: "new", revisionId: revision });
    const action = body.requests[0];
    if (action.insertText) content += action.insertText.text;
    if (action.replaceAllText) content = content.replaceAll(action.replaceAllText.containsText.text, action.replaceAllText.replaceText);
    revision = "rev-2";
    return HttpResponse.json({ writeControl: { requiredRevisionId: revision }, replies: [{ replaceAllText: { occurrencesChanged: 2 } }] });
  }
  return HttpResponse.json({ documentId: "doc-1", title: "Example", revisionId: revision, tabs: [{ tabProperties: { tabId: "tab-1" }, documentTab: { body: { content: [{ paragraph: { elements: [{ textRun: { content } }] } }] } } }] });
});

journey("docs", async ({ call, account }) => {
  content = "One match. Second match.\n"; revision = "rev-1"; requests.length = 0;
  const doc = { account, document_id: "doc-1" };
  expect(await call("get_document", doc)).toMatchObject({ document_id: "doc-1", title: "Example", revision: "rev-1" });
  expect((await call("read_document", doc)).text).toContain(content);
  expect(await call("create_document", { account, title: "New" })).toMatchObject({ document_id: "new", created: 1 });
  expect(requests.at(-1)).toEqual({ title: "New" });
  expect(await call("append_document_text", { ...doc, text: "Added" })).toMatchObject({ inserted: 1 });
  expect((await call("read_document", doc)).text).toContain("Added");
  expect(await call("replace_document_text", { ...doc, match: "match", replacement: "found", revision: "rev-2", expected_count: 2 })).toMatchObject({ replaced: 2 });
  expect(requests.at(-1).writeControl.requiredRevisionId).toBe("rev-2");
  expect((await call("read_document", doc)).text).toContain("One found. Second found.");
  expect((await call("export_document", { ...doc, format: "text" })).text).toContain("Second found");
}, () => registerGoogleArea(route));
