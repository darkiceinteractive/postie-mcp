import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { microsoftJourney } from "./microsoft";

const messages: any[] = [];
const posts: any[] = [];
const route = http.all("https://graph.test/v1.0/*", async ({ request }) => {
  const path = new URL(request.url).pathname;
  if (!/^\/v1\.0\/(me\/joinedTeams|teams\/)/.test(path)) return;
  if (request.method === "POST") {
    const body: any = await request.json(); posts.push({ path, body });
    const message = { id: `m${messages.length + 1}`, body: body.body, ...(path.endsWith("/replies") ? { replyToId: "m1" } : {}) };
    messages.push(message); return HttpResponse.json(message);
  }
  if (path.endsWith("/me/joinedTeams")) return HttpResponse.json({ value: [{ id: "t1" }] });
  if (path.endsWith("/teams/t1/channels")) return HttpResponse.json({ value: [{ id: "c1", displayName: "Team" }] });
  if (path.endsWith("/teams/t1/channels/c1")) return HttpResponse.json({ id: "c1", displayName: "Team" });
  if (path.endsWith("/messages")) return HttpResponse.json({ value: messages });
  if (path.endsWith("/messages/m1")) return HttpResponse.json(messages[0]);
  return new HttpResponse(null, { status: 404 });
});

microsoftJourney("chat", async ({ call, account }) => {
  messages.length = 0; posts.length = 0;
  messages.push({ id: "m1", body: { content: "First message" }, from: { user: { displayName: "Sender" } } });
  const dest = { account, space_id: "channel:t1:c1" };
  expect((await call("list_chat_spaces", { account, kind: "channel" })).items).toEqual([expect.objectContaining({ space_id: "channel:t1:c1", title: expect.stringContaining("Team") })]);
  expect(await call("get_chat_space", dest)).toMatchObject({ space_id: "channel:t1:c1", threaded: true });
  expect((await call("list_chat_messages", dest)).items).toEqual([expect.objectContaining({ message_id: "m1", text: expect.stringContaining("First message") })]);
  expect(await call("get_chat_message", { ...dest, message_id: "m1" })).toMatchObject({ text: expect.stringContaining("First message") });
  expect(await call("send_chat_message", { ...dest, text: "Hello" })).toMatchObject({ destination: "channel:t1:c1", message_id: "m2" });
  expect(posts.at(-1)).toMatchObject({ body: { body: { contentType: "text", content: "Hello" } } });
  expect(await call("reply_chat_message", { ...dest, thread_id: "m1", text: "Reply" })).toMatchObject({ message_id: "m3" });
  expect(posts.at(-1)).toMatchObject({ path: expect.stringContaining("/messages/m1/replies"), body: { body: { contentType: "text", content: "Reply" } } });
  expect((await call("list_chat_messages", dest)).items.map((m: any) => m.message_id)).toEqual(["m1", "m2", "m3"]);
}, () => registerGoogleArea(route));
