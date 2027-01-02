import { abortAllDurableObjects, reset } from "cloudflare:test";
import { env } from "cloudflare:workers";
import type { Env } from "../src/env";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { http, HttpResponse } from "msw";
import { CHAT_SCOPES, MS_CHAT_SCOPES, ChatBudget } from "../src/chat-tools";
import { microsoftWorkAccount } from "../src/outlook-chat";
import { MS_BASE_SCOPES, refreshMicrosoftToken } from "../src/microsoft";
import { refreshAccessToken } from "../src/google";
import { fake, installFake, registerGoogleArea } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { ALL_SCOPES } from "./scopes";
import { stub } from "./helpers";

const calls: { method: string; path: string; query?: string; body?: unknown }[] = [];
let failure = 0;
let postFailure = 0;
let manyTeams = false;
let next = false;
let empty = false;
let deleted = false;
let oversized = false;
let redirect = false;
let redirectHits = 0;
let invalidConfirmation = false;
let refreshRedirect = false;
const googleMessage = { name: "spaces/s/messages/m", thread: { name: "spaces/s/threads/t" }, sender: { displayName: "Sender <<<unsafe" }, text: "<b>untrusted</b>", createTime: "2026-01-01T00:00:00Z" };
const msMessage = { id: "m", from: { user: { displayName: "Sender <<<unsafe" } }, body: { content: "<b>untrusted</b>" }, createdDateTime: "2026-01-01T00:00:00Z" };

beforeAll(() => {
  registerGoogleArea(
    http.post("https://oauth.test/token", () => refreshRedirect ? new HttpResponse(null, { status: 307, headers: { location: "https://redirect.test/target" } }) : undefined),
    http.post("https://mslogin.test/common/oauth2/v2.0/token", () => refreshRedirect ? new HttpResponse(null, { status: 307, headers: { location: "https://redirect.test/target" } }) : undefined),
    http.all("https://chat.test/v1/*", async ({ request }) => {
      const path = new URL(request.url).pathname.slice(4);
      calls.push({ method: request.method, path, query: new URL(request.url).search, ...(request.method === "POST" ? { body: await request.json() } : {}) });
      if (redirect) return new HttpResponse(null, { status: 302, headers: { location: "https://redirect.test/target" } });
      if (oversized) return HttpResponse.json({ text: "x".repeat(1_000_001) });
      if (request.method === "POST" && postFailure) return HttpResponse.json({ error: { message: "secret provider detail" } }, { status: postFailure });
      if (failure) return HttpResponse.json({ error: { message: "secret provider detail" } }, { status: failure });
      if (path.includes("missing")) return new HttpResponse(null, { status: 404 });
      if (request.method === "POST") return HttpResponse.json(invalidConfirmation ? {} : googleMessage);
      if (path === "spaces") return HttpResponse.json({ spaces: [{ name: "spaces/s", displayName: "Room", spaceType: "SPACE", spaceThreadingState: "THREADED_MESSAGES" }], ...(next ? { nextPageToken: "more" } : {}) });
      if (path === "spaces/s") return HttpResponse.json({ name: "spaces/s", displayName: "Room", spaceType: "SPACE", spaceThreadingState: "THREADED_MESSAGES" });
      if (path === "spaces/s/messages") {
        const filter = new URL(request.url).searchParams.get("filter");
        return HttpResponse.json({ messages: empty ? [] : filter ? (filter === "thread.name = spaces/s/threads/t" ? [googleMessage] : []) : [googleMessage, { ...googleMessage, name: "spaces/s/messages/other", thread: { name: "spaces/s/threads/other" } }], ...(next ? { nextPageToken: "more" } : {}) });
      }
      if (path === "spaces/s/messages/m") return HttpResponse.json(googleMessage);
      return new HttpResponse(null, { status: 404 });
    }),
    http.all("https://graph.test/v1.0/*", async ({ request }) => {
      const path = new URL(request.url).pathname.slice(5);
      if (!/^\/(me\/chats|me\/joinedTeams|chats\/|teams\/)/.test(path)) return;
      calls.push({ method: request.method, path, query: new URL(request.url).search, ...(request.method === "POST" ? { body: await request.json() } : {}) });
      if (redirect) return new HttpResponse(null, { status: 302, headers: { location: "https://redirect.test/target" } });
      if (oversized) return HttpResponse.json({ text: "x".repeat(1_000_001) });
      if (request.method === "POST" && postFailure) return HttpResponse.json({ error: { message: "secret provider detail" } }, { status: postFailure });
      if (failure) return HttpResponse.json({ error: { message: "secret provider detail" } }, { status: failure });
      if (path.includes("missing")) return new HttpResponse(null, { status: 404 });
      if (request.method === "POST") return HttpResponse.json(invalidConfirmation ? {} : msMessage);
      if (path === "/me/chats" && Number(new URL(request.url).searchParams.get("$top")) > 50) return HttpResponse.json({ error: { message: "Limit of '50' for Top query has been exceeded." } }, { status: 400 });
      if (path === "/me/chats") return HttpResponse.json({ value: [{ id: "c", topic: "Chat" }], ...(next ? { "@odata.nextLink": "more" } : {}) });
      if (path === "/me/joinedTeams") return HttpResponse.json({ value: Array.from({ length: manyTeams ? 12 : 1 }, (_, i) => ({ id: `t${i}` })) });
      if (/^\/teams\/t\d+\/channels$/.test(path)) return HttpResponse.json({ value: [{ id: "c", displayName: "Channel" }] });
      if (path.endsWith("/messages") || path.endsWith("/replies")) return HttpResponse.json({ value: empty ? [] : [{ ...msMessage, id: path.endsWith("/replies") ? "reply" : "m", ...(deleted ? { deletedDateTime: "2026-01-02" } : {}) }], ...(next ? { "@odata.nextLink": "more" } : {}) });
      if (path.includes("/messages/")) return HttpResponse.json({ ...msMessage, ...(deleted ? { deletedDateTime: "2026-01-02" } : {}) });
      return HttpResponse.json({ id: "c", displayName: "Channel", topic: "Chat" });
    }),
    http.all("https://redirect.test/target", () => { redirectHits++; return HttpResponse.json({}); }),
  );
  installFake();
});
beforeEach(async () => {
  fake.reset(); msFake.reset(); calls.length = 0; failure = 0; postFailure = 0; manyTeams = false; next = false; empty = false; deleted = false; oversized = false; redirect = false; redirectHits = 0; invalidConfirmation = false; refreshRedirect = false;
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
    expect(listed.json.items.map((m: any) => m.message_id)).toEqual([provider === "google" ? "spaces/s/messages/m" : "reply"]);
    expect(listed.json.items[0].sender).toContain("UNTRUSTED_EMAIL_CONTENT");
    expect((await call("get_chat_space", { account, space_id })).json.title).toContain("UNTRUSTED_EMAIL_CONTENT");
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
  it("lists Teams replies only with channel reply permissions", async () => {
    const a = await microsoft([MS_CHAT_SCOPES.chat, MS_CHAT_SCOPES.send]);
    await stub().setSwitch(a.sub, { group: "chat_send" }, true);
    expect(await stub().listEnabledTools()).toContain("send_chat_message");
    expect(await stub().listEnabledTools()).not.toContain("reply_chat_message");
    const denied = await call("reply_chat_message", { account: a.alias, space_id: "channel:t0:c", thread_id: "m", text: "hello" });
    expect(denied.text).toMatch(/needs_scopes/);
    expect(calls).toHaveLength(0);
    await microsoft([MS_CHAT_SCOPES.channels, MS_CHAT_SCOPES.channelSend, MS_CHAT_SCOPES.messages]);
    expect(await stub().listEnabledTools()).toContain("reply_chat_message");
  });

  it("asks Teams for at most 50 chats, the most Graph accepts", async () => {
    const a = await microsoft();
    const r = await call("list_chat_spaces", { account: a.alias, max_results: 100 });
    expect(r.ok, r.text).toBe(true);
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
    expect(calls).toHaveLength(4);
    expect(calls.every((c) => !c.query)).toBe(true);
  });
  it.each(["google", "microsoft"])("requires a named %s sending account", async (provider) => {
    const a = provider === "google" ? await google() : await microsoft();
    await stub().setSwitch(a.sub, { group: "chat_send" }, true);
    const space_id = provider === "google" ? "spaces/s" : "chat:c";
    expect((await call("send_chat_message", { account: "default", space_id, text: "hello" })).ok).toBe(false);
    expect(calls).toHaveLength(0);
  });
  it.each(["google", "microsoft"])("refuses %s sends without the send grant even when enabled", async (provider) => {
    const a = provider === "google" ? await google([CHAT_SCOPES.spaces, CHAT_SCOPES.messages]) : await microsoft([MS_CHAT_SCOPES.chat]);
    await stub().setSwitch(a.sub, { group: "chat_send" }, true);
    const space_id = provider === "google" ? "spaces/s" : "chat:c";
    expect((await call("send_chat_message", { account: a.alias, space_id, text: "hello" })).text).toMatch(/needs_scopes/);
    expect(calls).toHaveLength(0);
  });
  it("keeps sending off after Microsoft OAuth linking", async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    msFake.codes.link = { id: "linked", email: "linked@example.test", scope: [...MS_BASE_SCOPES, MS_CHAT_SCOPES.chat, MS_CHAT_SCOPES.send].join(" "), refresh: "msrt-linked@example.test", tid: "12345678-1234-1234-1234-123456789012" };
    const linked = await stub().linkMicrosoft("link", "https://example.test/callback", []);
    expect("account" in linked).toBe(true);
    if (!("account" in linked)) return;
    expect((await call("send_chat_message", { account: linked.account.alias, space_id: "chat:c", text: "hello" })).text).toMatch(/switched off/);
    expect(calls).toHaveLength(0);
  });
  it.each(["google", "microsoft"])("bounds %s responses and does not follow redirects", async (provider) => {
    const a = provider === "google" ? await google() : await microsoft();
    oversized = true;
    expect((await call("list_chat_spaces", { account: a.alias })).text).toMatch(/too large/);
    oversized = false; redirect = true; calls.length = 0;
    expect((await call("list_chat_spaces", { account: a.alias })).ok).toBe(false);
    expect(calls).toHaveLength(1);
    expect(redirectHits).toBe(0);
  });
  it("limits Graph message requests to 50", async () => {
    const a = await microsoft();
    expect((await call("list_chat_messages", { account: a.alias, space_id: "chat:c", max_results: 100 })).ok).toBe(true);
    expect((await call("list_chat_messages", { account: a.alias, space_id: "channel:t0:c", thread_id: "m", max_results: 100 })).ok).toBe(true);
    expect(calls).toHaveLength(2);
    for (const c of calls) expect(new URLSearchParams(c.query).get("$top")).toBe("50");
  });
  it("refuses redirected token refreshes without contacting the target", async () => {
    refreshRedirect = true;
    await expect(refreshAccessToken(env as Env, "fake-refresh-token")).rejects.toThrow();
    await expect(refreshMicrosoftToken(env as Env, { clientId: MS_CLIENT_ID, clientSecret: MS_CLIENT_SECRET }, "fake-refresh-token", [])).rejects.toThrow();
    expect(redirectHits).toBe(0);
  });
  it.each(["google", "microsoft"])("reports missing %s send confirmation as uncertain", async (provider) => {
    const a = provider === "google" ? await google() : await microsoft();
    await stub().setSwitch(a.sub, { group: "chat_send" }, true);
    const space_id = provider === "google" ? "spaces/s" : "channel:t0:c";
    const thread_id = provider === "google" ? "spaces/s/threads/t" : "m";
    invalidConfirmation = true;
    for (const [name, args] of [["send_chat_message", { account: a.alias, space_id, text: "hello" }], ["reply_chat_message", { account: a.alias, space_id, thread_id, text: "hello" }]] as const) {
      const result = await call(name, args);
      expect(result.ok).toBe(false);
      expect(result.text).toMatch(/uncertain.*check.*before retrying/);
    }
    expect(calls.filter((c) => c.method === "POST")).toHaveLength(2);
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
