import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { http, HttpResponse } from "msw";
import { CHAT_SCOPES, MS_CHAT_SCOPES, ChatBudget } from "../src/chat-tools";
import { microsoftWorkAccount } from "../src/outlook-chat";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { fake, installFake, registerGoogleArea } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { ALL_SCOPES } from "./scopes";
import { stub } from "./helpers";

const calls: { method: string; path: string; body?: unknown }[] = [];
let failure = 0;
let postFailure = 0;
let manyTeams = false;
let next = false;
let empty = false;
let deleted = false;
const googleMessage = { name: "spaces/s/messages/m", thread: { name: "spaces/s/threads/t" }, text: "<b>untrusted</b>", createTime: "2026-01-01T00:00:00Z" };
const msMessage = { id: "m", body: { content: "<b>untrusted</b>" }, createdDateTime: "2026-01-01T00:00:00Z" };

beforeAll(() => {
  registerGoogleArea(
    http.all("https://chat.googleapis.com/v1/*", async ({ request }) => {
      const path = new URL(request.url).pathname.slice(4);
      calls.push({ method: request.method, path, ...(request.method === "POST" ? { body: await request.json() } : {}) });
      if (request.method === "POST" && postFailure) return HttpResponse.json({ error: { message: "secret provider detail" } }, { status: postFailure });
      if (failure) return HttpResponse.json({ error: { message: "secret provider detail" } }, { status: failure });
      if (path.includes("missing")) return new HttpResponse(null, { status: 404 });
      if (request.method === "POST") return HttpResponse.json(googleMessage);
      if (path === "spaces") return HttpResponse.json({ spaces: [{ name: "spaces/s", displayName: "Room", spaceType: "SPACE", spaceThreadingState: "THREADED_MESSAGES" }], ...(next ? { nextPageToken: "more" } : {}) });
      if (path === "spaces/s") return HttpResponse.json({ name: "spaces/s", displayName: "Room", spaceType: "SPACE", spaceThreadingState: "THREADED_MESSAGES" });
      if (path === "spaces/s/messages") return HttpResponse.json({ messages: empty ? [] : [googleMessage], ...(next ? { nextPageToken: "more" } : {}) });
      if (path === "spaces/s/messages/m") return HttpResponse.json(googleMessage);
      return new HttpResponse(null, { status: 404 });
    }),
    http.all("https://graph.test/v1.0/*", async ({ request }) => {
      const path = new URL(request.url).pathname.slice(5);
      if (!/^\/(me\/chats|me\/joinedTeams|chats\/|teams\/)/.test(path)) return;
      calls.push({ method: request.method, path, ...(request.method === "POST" ? { body: await request.json() } : {}) });
      if (request.method === "POST" && postFailure) return HttpResponse.json({ error: { message: "secret provider detail" } }, { status: postFailure });
      if (failure) return HttpResponse.json({ error: { message: "secret provider detail" } }, { status: failure });
      if (path.includes("missing")) return new HttpResponse(null, { status: 404 });
      if (request.method === "POST") return HttpResponse.json(msMessage);
      if (path === "/me/chats") return HttpResponse.json({ value: [{ id: "c", topic: "Chat" }], ...(next ? { "@odata.nextLink": "more" } : {}) });
      if (path === "/me/joinedTeams") return HttpResponse.json({ value: Array.from({ length: manyTeams ? 12 : 1 }, (_, i) => ({ id: `t${i}` })) });
      if (/^\/teams\/t\d+\/channels$/.test(path)) return HttpResponse.json({ value: [{ id: "c", displayName: "Channel" }] });
      if (path.endsWith("/messages") || path.endsWith("/replies")) return HttpResponse.json({ value: empty ? [] : [{ ...msMessage, ...(deleted ? { deletedDateTime: "2026-01-02" } : {}) }], ...(next ? { "@odata.nextLink": "more" } : {}) });
      if (path.includes("/messages/")) return HttpResponse.json({ ...msMessage, ...(deleted ? { deletedDateTime: "2026-01-02" } : {}) });
      return HttpResponse.json({ id: "c", displayName: "Channel", topic: "Chat" });
    }),
  );
  installFake();
});
beforeEach(async () => {
  fake.reset(); msFake.reset(); calls.length = 0; failure = 0; postFailure = 0; manyTeams = false; next = false; empty = false; deleted = false;
  await reset(); await abortAllDurableObjects();
});

const call = async (name: string, args: Record<string, unknown>) => {
  const result = await stub().callTool(name, args, "https://example.test");
  return { ...result, json: result.ok ? JSON.parse(result.text) : undefined };
};
async function google(scopes = Object.values(CHAT_SCOPES), eligible = true) {
  return stub().upsertAccount({ sub: "google", email: "g@example.test", refreshToken: "rt-g@example.test", scopes: [...ALL_SCOPES, ...scopes], chatEligible: eligible });
}
async function microsoft(scopes: string[] = Object.values(MS_CHAT_SCOPES), eligible = true) {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  return stub().upsertAccount({ sub: "ms:one", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: [...MS_BASE_SCOPES, ...scopes], provider: "microsoft", chatEligible: eligible });
}

describe("chat", () => {
  it.each(["google", "microsoft"])("runs each read and write tool for %s", async (provider) => {
    const a = provider === "google" ? await google() : await microsoft();
    const account = a.alias;
    const space_id = provider === "google" ? "spaces/s" : "channel:t0:c";
    const thread_id = provider === "google" ? "spaces/s/threads/t" : "m";
    const message_id = provider === "google" ? "spaces/s/messages/m" : "m";
    expect((await call("list_chat_spaces", { account, kind: provider === "google" ? "chat" : "channel" })).ok).toBe(true);
    expect((await call("get_chat_space", { account, space_id })).ok).toBe(true);
    const listed = await call("list_chat_messages", { account, space_id, thread_id });
    expect(listed.json.items[0].text).toContain("UNTRUSTED_EMAIL_CONTENT");
    expect((await call("get_chat_message", { account, space_id, message_id })).ok).toBe(true);
    expect((await call("send_chat_message", { account, space_id, text: "hello" })).text).toMatch(/switched off/);
    await stub().setSwitch(a.sub, { group: "chat_send" }, true);
    expect((await call("send_chat_message", { account, space_id, text: "hello" })).ok).toBe(true);
    expect((await call("reply_chat_message", { account, space_id, thread_id, text: "reply" })).ok).toBe(true);
    expect(calls.filter((c) => c.method === "POST")).toHaveLength(2);
  });
  it.each(["google", "microsoft"])("refuses personal or unknown %s accounts", async (provider) => {
    const a = provider === "google" ? await google(undefined, false) : await microsoft(undefined, false);
    expect((await call("list_chat_spaces", { account: a.alias })).text).toMatch(/unavailable/);
    expect(calls).toHaveLength(0);
  });
  it("classifies Microsoft personal and unknown tenants as ineligible", () => {
    const token = (tid: string) => `x.${btoa(JSON.stringify({ tid }))}.x`;
    expect(microsoftWorkAccount(token("9188040d-6c67-4c5b-b112-36a304b66dad"))).toBe(false);
    expect(microsoftWorkAccount()).toBe(false);
    expect(microsoftWorkAccount(token("12345678-1234-1234-1234-123456789012"))).toBe(true);
  });
  it("keeps direct chats available without the channel grants", async () => {
    const a = await microsoft([MS_CHAT_SCOPES.chat]);
    expect((await call("list_chat_spaces", { account: a.alias })).ok).toBe(true);
    expect((await call("list_chat_spaces", { account: a.alias, kind: "channel" })).text).toMatch(/needs_scopes/);
    expect((await call("list_chat_messages", { account: a.alias, space_id: "chat:c" })).ok).toBe(true);
    expect((await call("list_chat_messages", { account: a.alias, space_id: "channel:t0:c" })).text).toMatch(/needs_scopes/);
  });
  it.each(["google", "microsoft"])("refuses %s reads without permission or with the switch off", async (provider) => {
    const a = provider === "google" ? await google([]) : await microsoft([]);
    expect((await call("list_chat_spaces", { account: a.alias })).text).toMatch(/needs_scopes/);
    await stub().setSwitch(a.sub, { group: "chat" }, false);
    expect((await call("list_chat_spaces", { account: a.alias })).text).toMatch(/switched off/);
  });
  it.each(["google", "microsoft"])("returns empty and capped %s lists", async (provider) => {
    const a = provider === "google" ? await google() : await microsoft();
    const space_id = provider === "google" ? "spaces/s" : "chat:c";
    empty = true;
    expect((await call("list_chat_messages", { account: a.alias, space_id })).json.items).toEqual([]);
    empty = false; next = true;
    expect((await call("list_chat_messages", { account: a.alias, space_id })).json).toMatchObject({ truncated: true, note: expect.any(String) });
  });
  it("caps team discovery within the request budget", async () => {
    const a = await microsoft(); manyTeams = true;
    const r = await call("list_chat_spaces", { account: a.alias, kind: "channel" });
    expect(r.json.truncated).toBe(true);
    expect(calls).toHaveLength(8);
  });
  it("refuses a request that exceeds the provider budget", () => {
    const budget = new ChatBudget();
    for (let i = 0; i < 8; i++) budget.take();
    expect(() => budget.take()).toThrow(/budget exceeded/);
  });
  it.each(["google", "microsoft"])("does not post to a stale %s destination", async (provider) => {
    const a = provider === "google" ? await google() : await microsoft();
    await stub().setSwitch(a.sub, { group: "chat_send" }, true);
    const space_id = provider === "google" ? "spaces/missing" : "chat:missing";
    expect((await call("send_chat_message", { account: a.alias, space_id, text: "hello" })).ok).toBe(false);
    expect(calls.some((c) => c.method === "POST")).toBe(false);
  });
  it.each(["google", "microsoft"])("maps %s errors without provider details", async (provider) => {
    const a = provider === "google" ? await google() : await microsoft(); failure = 403;
    const r = await call("list_chat_spaces", { account: a.alias });
    expect(r.text).toMatch(/error 403/);
    expect(r.text).not.toContain("secret provider detail");
  });
  it.each(["google", "microsoft"])("reports an uncertain %s send without retrying", async (provider) => {
    const a = provider === "google" ? await google() : await microsoft();
    await stub().setSwitch(a.sub, { group: "chat_send" }, true);
    postFailure = 503;
    const space_id = provider === "google" ? "spaces/s" : "chat:c";
    const r = await call("send_chat_message", { account: a.alias, space_id, text: "hello" });
    expect(r.text).toMatch(/uncertain/);
    expect(calls.filter((c) => c.method === "POST")).toHaveLength(1);
  });
  it("omits deleted Teams messages and refuses a deleted message", async () => {
    const a = await microsoft(); deleted = true;
    expect((await call("list_chat_messages", { account: a.alias, space_id: "chat:c" })).json.items).toEqual([]);
    expect((await call("get_chat_message", { account: a.alias, space_id: "chat:c", message_id: "m" })).text).toMatch(/deleted/);
  });
  it("refuses direct chat replies", async () => {
    const a = await microsoft(); await stub().setSwitch(a.sub, { group: "chat_send" }, true);
    expect((await call("reply_chat_message", { account: a.alias, space_id: "chat:c", thread_id: "m", text: "hello" })).text).toMatch(/not available/);
    expect(calls).toHaveLength(0);
  });
});
