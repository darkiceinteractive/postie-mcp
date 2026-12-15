import { expect } from "vitest";
import { http, HttpResponse } from "msw";
import { registerGoogleArea } from "../fake-google";
import { journey } from "./connector";

const messages: any[] = [];
const posts: { body: any; query: string }[] = [];
const space = { name: "spaces/s", displayName: "Team", spaceType: "SPACE", spaceThreadingState: "THREADED_MESSAGES" };
const route = http.all("https://chat.googleapis.com/v1/*", async ({ request }) => {
  const url = new URL(request.url);
  if (request.method === "POST") {
    const body: any = await request.json(); posts.push({ body, query: url.search });
    const message = { name: `spaces/s/messages/m${messages.length + 1}`, text: body.text, thread: body.thread ?? { name: "spaces/s/threads/t" } };
    messages.push(message); return HttpResponse.json(message);
  }
  if (url.pathname.endsWith("/spaces")) return HttpResponse.json({ spaces: [space] });
  if (url.pathname.endsWith("/spaces/s")) return HttpResponse.json(space);
  if (url.pathname.endsWith("/messages")) return HttpResponse.json({ messages });
  return HttpResponse.json(messages.find(m => url.pathname.endsWith(m.name)));
});

journey("chat", async ({ call, account }) => {
  messages.length = 0; posts.length = 0;
  messages.push({ name: "spaces/s/messages/m1", text: "First message", thread: { name: "spaces/s/threads/t" }, sender: { displayName: "Sender" } });
  const dest = { account, space_id: "spaces/s" };
  expect((await call("list_chat_spaces", { account })).items).toEqual([expect.objectContaining({ space_id: "spaces/s", title: expect.stringContaining("Team") })]);
  expect(await call("get_chat_space", dest)).toMatchObject({ space_id: "spaces/s", threaded: true });
  expect((await call("list_chat_messages", dest)).items).toEqual([expect.objectContaining({ message_id: "spaces/s/messages/m1", text: expect.stringContaining("First message") })]);
  expect(await call("get_chat_message", { ...dest, message_id: "spaces/s/messages/m1" })).toMatchObject({ text: expect.stringContaining("First message") });
  expect(await call("send_chat_message", { ...dest, text: "Hello" })).toMatchObject({ destination: "spaces/s", message_id: "spaces/s/messages/m2" });
  expect(posts.at(-1)?.body).toEqual({ text: "Hello" });
  expect(await call("reply_chat_message", { ...dest, thread_id: "spaces/s/threads/t", text: "Reply" })).toMatchObject({ message_id: "spaces/s/messages/m3" });
  expect(posts.at(-1)).toMatchObject({ body: { text: "Reply", thread: { name: "spaces/s/threads/t" } }, query: expect.stringContaining("REPLY_MESSAGE_OR_FAIL") });
  expect((await call("list_chat_messages", dest)).items.map((m: any) => m.message_id)).toEqual(["spaces/s/messages/m1", "spaces/s/messages/m2", "spaces/s/messages/m3"]);
}, () => registerGoogleArea(route));
