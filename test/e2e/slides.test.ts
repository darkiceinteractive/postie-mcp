import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { journey } from "./connector";

let slideText = "Old body";
const writes: any[] = [];
const shape = (text: string, type: string) => ({ shape: { placeholder: { type }, text: { textElements: [{ textRun: { content: text } }] } } });
const route = http.all("https://gapi.test/*", async ({ request }) => {
  const url = new URL(request.url);
  if (url.pathname.endsWith("/export")) return new HttpResponse("export");
  if (url.pathname.startsWith("/drive/")) return HttpResponse.json({ mimeType: "application/vnd.google-apps.presentation" });
  if (request.method === "POST") {
    const body: any = await request.json(); writes.push(body);
    if (url.pathname === "/v1/presentations") return HttpResponse.json({ presentationId: "created" });
    if (body.requests[0].replaceAllText) slideText = slideText.replaceAll(body.requests[0].replaceAllText.containsText.text, body.requests[0].replaceAllText.replaceText);
    return HttpResponse.json({ replies: [{ replaceAllText: { occurrencesChanged: 1 } }] });
  }
  if (url.pathname.includes("/pages/")) return HttpResponse.json({ objectId: "s1", pageElements: [shape("Heading", "TITLE"), shape(slideText, "BODY")] });
  return HttpResponse.json({ presentationId: "deck", title: "Example", revisionId: "rev1", slides: [{ objectId: "s1" }] });
});

journey("slides", async ({ call, account }) => {
  slideText = "Old body"; writes.length = 0;
  const deck = { account, presentation_id: "deck" };
  expect(await call("get_presentation", deck)).toMatchObject({ presentation_id: "deck", revision: "rev1", slide_count: 1 });
  expect((await call("read_slides", deck)).slides[0]).toMatchObject({ id: "s1", title: expect.stringContaining("Heading"), text: expect.stringContaining("Old body") });
  expect(await call("create_presentation", { account, title: "New" })).toMatchObject({ presentation_id: "created", count: 1 });
  expect(writes.at(-1)).toEqual({ title: "New" });
  const added = await call("append_slide", { ...deck, title: "Title", text: "Body" });
  expect(added).toMatchObject({ count: 1, slide_id: expect.any(String) });
  expect(writes.at(-1).requests).toEqual([expect.objectContaining({ createSlide: expect.objectContaining({ objectId: added.slide_id }) }), expect.objectContaining({ insertText: expect.objectContaining({ text: "Title" }) }), expect.objectContaining({ insertText: expect.objectContaining({ text: "Body" }) })]);
  expect(await call("replace_slide_text", { ...deck, slide_id: "s1", find: "Old", replace: "New", revision: "rev1" })).toMatchObject({ count: 1 });
  expect(writes.at(-1)).toMatchObject({ writeControl: { requiredRevisionId: "rev1" }, requests: [{ replaceAllText: { pageObjectIds: ["s1"] } }] });
  expect((await call("read_slides", deck)).slides[0].text).toContain("New body");
  expect(await call("export_presentation", { ...deck, format: "pdf" })).toMatchObject({ format: "pdf", bytes: 6, base64: "ZXhwb3J0" });
}, () => registerGoogleArea(route));
