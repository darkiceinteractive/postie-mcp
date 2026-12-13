import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { microsoftJourney } from "./microsoft";

const requests: string[] = [];
const route = http.get("https://graph.test/v1.0/me/drive/items/*", ({ request }) => {
  const path = new URL(request.url).pathname; requests.push(path);
  if (path.endsWith("/content")) return new HttpResponse("pdf");
  return HttpResponse.json({ id: "deck", name: "Example.pptx", eTag: "rev1", file: { mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" } });
});

microsoftJourney("slides", async ({ call, deny, account }) => {
  requests.length = 0;
  const deck = { account, presentation_id: "deck" };
  expect(await call("get_presentation", deck)).toMatchObject({ presentation_id: "deck", title: expect.stringContaining("Example.pptx"), revision: "rev1" });
  expect(await call("export_presentation", { ...deck, format: "pdf" })).toMatchObject({ format: "pdf", bytes: 3, base64: "cGRm" });
  expect(requests.some(p => p.endsWith("/content"))).toBe(true);
  const before = requests.length;
  for (const [name, args] of [
    ["read_slides", deck], ["create_presentation", { account, title: "New" }],
    ["append_slide", { ...deck, title: "Title", text: "Body" }],
    ["replace_slide_text", { ...deck, slide_id: "s1", find: "x", replace: "y", revision: "rev1" }],
  ] as const) expect(await deny(name, args)).toMatch(/not available/i);
  expect(requests).toHaveLength(before);
}, () => registerGoogleArea(route));
