import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { microsoftJourney } from "./microsoft";

const requests: string[] = [];
const pptx = "UEsDBBQAAAAIAAJyjV0ZVkXhigAAAPkAAAAUAAAAcHB0L3ByZXNlbnRhdGlvbi54bWyNzzsKwzAMBuCrBB+gSjN0MEmmLoFewsR2bfBDSAr0+HUflBQ6dJN+8X+gETWSY1fESKylu+VUWOOkgghqAF6Dy4YPFV1pN18pG2krXWHfywmGvj9BNrGoN0L/INX7uLpzXbfcrBdCLj1RDhFZzSNqTnaxF5bP3JGOdlK02EHBj/T4SGFfhO9H5ztQSwMEFAAAAAgAAnKNXYHiUDSRAAAAbgEAAB8AAABwcHQvX3JlbHMvcHJlc2VudGF0aW9uLnhtbC5yZWxzvZC7CgIxEEV/JeQDdnZTWMhmK5ttxR8IyeSBeZFE0L83iMIKW1hZ3rlw5nDnM3rRXIrVulzJPfhYObWt5SNAlRaDqEPKGHujUwmi9VgMZCGvwiCwcTxA2TLoMm+ZZFWcllVNlFweGX9hJ62dxFOSt4Cx7byA6p3CDhTFYOP0Fd/Xaeg0CvsS7E8S7CMBX/MuT1BLAwQUAAAACAACco1d5gyV/XUAAAC8AAAAFQAAAHBwdC9zbGlkZXMvc2xpZGUxLnhtbI2OSwrDMAxErxJygCrtogvj+BI9gajVxGDLQha0x68duukumwfDfBgvruU4fUrm5mSddzNxAO25U8F2qULcvVfVgtalbiBKjdjQUuWS4bYsdyiYeP6N4JmRqPhOvP31g0cnAzpg4ZFTpOnqYYhBPdgjcJwOX1BLAwQUAAAACAACco1dJSEBTnUAAAC8AAAAFQAAAHBwdC9zbGlkZXMvc2xpZGUyLnhtbI2OSwrDMAxErxJygCpk0YVxfImcQNRqYrBlIQva49cO3XTXzYNhPowX13Kc3iVzc7LNp5k4gPY4qWC7VSHu3rNqQetSDxClRmxoqXLJsC7LHQomnr8j+M9IVHwlPn76waOTAR2wsOcUaVo9DDGoF3sErtPhA1BLAQIUAxQAAAAIAAJyjV0ZVkXhigAAAPkAAAAUAAAAAAAAAAAAAACAAQAAAABwcHQvcHJlc2VudGF0aW9uLnhtbFBLAQIUAxQAAAAIAAJyjV2B4lA0kQAAAG4BAAAfAAAAAAAAAAAAAACAAbwAAABwcHQvX3JlbHMvcHJlc2VudGF0aW9uLnhtbC5yZWxzUEsBAhQDFAAAAAgAAnKNXeYMlf11AAAAvAAAABUAAAAAAAAAAAAAAIABigEAAHBwdC9zbGlkZXMvc2xpZGUxLnhtbFBLAQIUAxQAAAAIAAJyjV0lIQFOdQAAALwAAAAVAAAAAAAAAAAAAACAATICAABwcHQvc2xpZGVzL3NsaWRlMi54bWxQSwUGAAAAAAQABAAVAQAA2gIAAAAA";
const payload = Uint8Array.from(atob(pptx), c => c.charCodeAt(0));
const route = http.get("https://graph.test/v1.0/me/drive/items/*", ({ request }) => {
  const url = new URL(request.url), path = url.pathname; requests.push(path);
  if (path.endsWith("/content")) return url.searchParams.get("format") === "pdf" ? new HttpResponse("pdf") : new HttpResponse(payload);
  return HttpResponse.json({ id: "deck", name: "Example.pptx", eTag: "rev1", file: { mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" } });
});
const session = http.post(/^https:\/\/graph\.test\/v1\.0\/me\/drive\/root:\/.*:\/createUploadSession$/, async ({ request }) => {
  expect(await request.json()).toMatchObject({ item: { "@microsoft.graph.conflictBehavior": "fail" } });
  return HttpResponse.json({ uploadUrl: "https://upload.test/presentation" });
});
const upload = http.put("https://upload.test/presentation", async ({ request }) => {
  expect(request.headers.get("authorization")).toBeNull();
  expect((await request.arrayBuffer()).byteLength).toBeGreaterThan(0);
  return HttpResponse.json({ id: "created-deck", name: "New.pptx" }, { status: 201 });
});

microsoftJourney("slides", async ({ call, deny, account }) => {
  requests.length = 0;
  const deck = { account, presentation_id: "deck" };
  expect(await call("get_presentation", deck)).toMatchObject({ presentation_id: "deck", title: expect.stringContaining("Example.pptx"), revision: "rev1" });
  expect(await call("export_presentation", { ...deck, format: "pdf" })).toMatchObject({ format: "pdf", bytes: 3, base64: "cGRm" });
  const read = await call("read_slides", { ...deck, start: 1, count: 2 });
  expect(read.slides.map((s: any) => s.id)).toEqual(["rId2", "rId1"]);
  expect(read.slides[0].text).toContain("Slide 2");
  expect(read.slides[1].text).toContain("Slide 1");
  expect(await call("create_presentation", { account, title: "New" })).toMatchObject({ presentation_id: "created-deck", count: 1 });
  expect(requests.some(p => p.endsWith("/content"))).toBe(true);
  const before = requests.length;
  for (const [name, args] of [
    ["append_slide", { ...deck, title: "Title", text: "Body" }],
    ["replace_slide_text", { ...deck, slide_id: "s1", find: "x", replace: "y", revision: "rev1" }],
  ] as const) expect(await deny(name, args)).toMatch(/not available/i);
  expect(requests).toHaveLength(before);
}, () => registerGoogleArea(route, session, upload));
