import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { http, HttpResponse } from "msw";
import { TASK_SCOPES } from "../src/tasks-tools";
import { ZOHO_CHAT_SCOPES } from "../src/zoho-chat";
import { ZOHO_BASE_SCOPES } from "../src/zoho";
import { installFake, registerGoogleArea, taskFixture } from "./fake-google";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake } from "./fake-zoho";
import { fresh, link } from "./e2e/connector";
import { stub } from "./helpers";

const calls: { method: string; url: URL; body?: unknown }[] = [];
const replies: { data?: unknown; status?: number; malformed?: boolean }[] = [];
const methods = () => calls.map(c => c.method);
const reply = (...data: unknown[]) => replies.push(...data.map(value => ({ data: value })));

// Override only task and chat endpoints. Account linking and token refresh still use the shared fakes.
beforeAll(() => {
  registerGoogleArea(http.all(/^https:\/\/(?:(?:gapi\.test|tasks\.googleapis\.com)\/tasks\/v1|chat\.googleapis\.com\/v1|graph\.test\/v1\.0\/(?:me\/joinedTeams|teams|chats)|zohomail\.test\/api\/tasks|cliq\.zoho\.com\.au\/api\/v2)(?:\/.*)?$/, async ({ request }) => {
    const url = new URL(request.url);
    const body = await request.text();
    calls.push({ method: request.method, url, body: body ? JSON.parse(body) : undefined });
    const response = replies.shift();
    if (!response) return new HttpResponse(null, { status: 500 });
    if (response.malformed) return new HttpResponse("incomplete");
    if (response.status === 204) return new HttpResponse(null, { status: 204 });
    const value = url.hostname === "zohomail.test" ? { data: response.data } : response.data;
    return new HttpResponse(JSON.stringify(value), { status: response.status ?? 200, headers: { "content-type": "application/json" } });
  }));
  installFake();
});

beforeEach(async () => {
  await fresh();
  calls.length = replies.length = 0;
});

async function zohoWith(scopes: string[]) {
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  zohoFake.codes.partial = { zuid: 701, email: "partial@example.test", scope: [...ZOHO_BASE_SCOPES, ...scopes].join(" ") };
  const linked = await stub().linkZoho("partial", "https://example.test/zoho/callback", ZOHO_BASE_SCOPES, "au");
  if ("error" in linked) throw new Error(linked.error);
  return linked.account;
}

const call = (name: string, args: Record<string, unknown>) => stub().callTool(name, args, "https://example.test");
async function success(name: string, args: Record<string, unknown>) {
  const result = await call(name, args);
  expect(result.ok, result.text).toBe(true);
  return JSON.parse(result.text);
}
async function denied(name: string, args: Record<string, unknown>, reason: RegExp) {
  const result = await call(name, args);
  expect(result.ok).toBe(false);
  expect(result.text).toMatch(reason);
}

const range = { due_after: "2026-12-01", due_before: "2026-12-04", text: "review" };
describe("Google Tasks through the Hub", () => {
  it("checks both exclusive bounds across pages and resolves a missing self link from the default list", async () => {
    const { account } = await link("tasks", "google");
    const row = (id: string, due?: string) => taskFixture({ id, title: "Item", notes: "Review", due, done: true });
    reply(
      { items: [row("early", range.due_after), row("late", range.due_before), row("undated")], nextPageToken: "page2" },
      { items: [{ ...row("target", "2026-12-03"), links: [{}, { link: "https://example.test/note" }] }] },
      { id: "inbox", title: "Inbox" },
    );
    const result = await success("list_tasks", { account, ...range, status: "done" });
    expect(result.tasks).toMatchObject([{ id: "target", list_id: "inbox", status: "done", link: "https://example.test/note" }]);
    expect(calls[1].url.searchParams.get("pageToken")).toBe("page2");
    expect(calls[1].url.searchParams.get("showHidden")).toBe("true");
    expect(calls[2].url.pathname).toMatch(/lists\/@default$/);
  });

  it("marks the true default after paginating past an unnamed list and an entry with no id", async () => {
    const { account } = await link("tasks", "google");
    reply({ items: [{ id: "secondary" }, {}], nextPageToken: "more" }, { items: [{ id: "main", title: "Main" }] }, { id: "main" });
    expect((await success("list_task_lists", { account })).lists).toMatchObject([{ id: "secondary", default: false }, { id: "main", default: true }]);
    expect(calls[1].url.searchParams.get("pageToken")).toBe("more");
  });

  it("creates a child with notes and limits the payload to supported fields", async () => {
    const { account } = await link("tasks", "google");
    reply({ id: "main" }, { id: "new", title: "Item", parent: "parent", notes: "Notes" });
    const result = await success("create_task", { account, list: "main", title: "Item", parent_id: "parent", notes: "Notes", importance: "high", reminder: "2026-12-01T08:00" });
    expect(calls[1].body).toEqual({ title: "Item", notes: "Notes" });
    expect(calls[1].url.searchParams.get("parent")).toBe("parent");
    expect(result.task.parent_id).toBe("parent");
    expect(result.note).toMatch(/reminder.*importance/);
  });

  it("rejects list lookups and creations without ids and refuses a malformed returned id before requesting tasks", async () => {
    const { account } = await link("tasks", "google");
    reply({}, {}, { id: "invalid id" });
    await denied("create_task", { account, title: "Item" }, /did not return the task list/);
    await denied("create_task_list", { account, name: "List" }, /did not return the new task list/);
    await denied("list_tasks", { account, list: "main" }, /Not a valid id/);
    expect(methods()).toEqual(["GET", "POST", "GET"]);
  });

  it.each([[404, /could not find/], [429, /rate limiting/], [503, /Google tasks error 503/]] as const)(
    "reports provider status %i and stops before creating a task", async (status, reason) => {
      const { account } = await link("tasks", "google");
      replies.push({ status, data: { error: { message: "Unavailable" } } });
      await denied("create_task", { account, title: "Item" }, reason);
      expect(methods()).toEqual(["GET"]);
    },
  );
});

const task = { id: "123", project: { id: "456", name: "Work" }, title: "Review", status: "In Progress" };
const ids = { task_id: "123", list_id: "456" };

describe("Zoho personal tasks through the Hub", () => {
  it("requires the read grant for edits, completion and deletion even with every write grant and switch enabled", async () => {
    const { create, update, delete: remove } = TASK_SCOPES.zoho;
    const { alias: account, sub } = await zohoWith([create, update, remove]);
    await stub().setSwitch(sub, { group: "tasks_delete" }, true);
    await denied("update_task", { account, ...ids, title: "Updated" }, /needs_scopes/);
    await denied("complete_task", { account, ...ids, done: true }, /needs_scopes/);
    await denied("delete_task", { account, ...ids }, /needs_scopes/);
    expect(calls).toHaveLength(0);
    reply(task);
    expect((await success("create_task", { account, title: task.title })).task.id).toBe(task.id);
    expect(methods()).toEqual(["POST"]);
  });

  it("filters both due boundaries, missing dates and nonmatching titles before reporting overflow", async () => {
    const { account } = await link("tasks", "zoho");
    const row = (day: string) => ({ ...task, id: day, dueDate: day + "/12/2026" });
    reply({ tasks: [task, row("01"), row("04"), { ...row("02"), id: "7", title: "Other" }, row("02"), row("03")] });
    const result = await success("list_tasks", { account, ...range, max_results: 1 });
    expect(result).toMatchObject({ more: true, tasks: [{ id: "02", due: "2026-12-02" }] });
  });

  it.each([42, "https://[", "/api/tasks/other?from=1", "/api/tasks/me?from=1&from=2", "/api/tasks/me?from=one"])(
    "refuses an invalid next page %s without a follow-up request", async nextPage => {
      const { account } = await link("tasks", "zoho");
      reply({ tasks: [task], paging: { nextPage } });
      await denied("list_tasks", { account }, /invalid task pagination/);
      expect(methods()).toEqual(["GET"]);
    },
  );

  it("caps project discovery at 100 distinct projects and reports a partial result", async () => {
    const { account } = await link("tasks", "zoho");
    const rows = Array.from({ length: 99 }, (_, i) => ({ project: { id: String(i) } }));
    reply({ tasks: rows, paging: { nextPage: "/api/tasks/me?from=99" } }, { tasks: [{ project: { id: "99" } }, { project: { id: "100" } }] });
    const result = await success("list_task_lists", { account });
    expect(result).toMatchObject({ partial: true, truncated: true });
    expect(result.lists).toHaveLength(100);
    expect(result.lists.at(-1).id).toBe("99");
  });

  it("rejects invalid project ids, malformed task rows, oversized pages and ambiguous detail responses", async () => {
    const { account } = await link("tasks", "zoho");
    reply({ tasks: [{}] }, { tasks: [null] }, { tasks: Array(101).fill(task) }, { tasks: [task, task] }, { tasks: [{ ...task, dueDate: "unknown" }] });
    await denied("list_task_lists", { account }, /valid project ID/);
    await denied("list_tasks", { account }, /did not return a task list/);
    await denied("list_tasks", { account }, /more tasks than requested/);
    await denied("get_task", { account, ...ids }, /did not return the requested task/);
    await denied("get_task", { account, ...ids }, /invalid task due date/);
  });

  it("rejects invalid personal task dates, local reminder times and unsupported ID formats before any request", async () => {
    const { account } = await link("tasks", "zoho");
    const create = { account, title: "Item" };
    await denied("create_task", { ...create, due: "2026-02-30" }, /valid task due date/);
    await denied("create_task", { ...create, due: "2026-12-01", due_time: "12:00" }, /offset time/);
    await denied("create_task", { ...create, parent_id: "abc" }, /parent task ID/);
    await denied("create_task", { ...create, link_message_id: "abc" }, /message ID/);
    await denied("update_task", { account, ...ids, reminder: "2026-12-01T12:00" }, /offset time/);
    expect(calls).toHaveLength(0);
  });

  it("does not repeat a create with no returned id or a status change with an unreadable result", async () => {
    const { account } = await link("tasks", "zoho");
    reply({}, { tasks: [task] }, {}, { tasks: [] });
    await denied("create_task", { account, title: "New" }, /did not confirm the created task/);
    await denied("complete_task", { account, ...ids, done: true }, /accepted the status change/);
    expect(methods()).toEqual(["POST", "GET", "PUT", "GET"]);
  });
});

const googleSpace = "spaces/one";
const cliqSpace = "cliq:CT_1";
describe("Chat through the Hub", () => {
  it("rejects Google messages and threads from a different space before reading them", async () => {
    const { account } = await link("chat", "google");
    await denied("get_chat_space", { account, space_id: "one" }, /Invalid Google Chat space/);
    await denied("get_chat_message", { account, space_id: googleSpace, message_id: "spaces/two/messages/m" }, /Invalid messages id/);
    await denied("list_chat_messages", { account, space_id: googleSpace, thread_id: "spaces/two/threads/t" }, /Invalid threads id/);
    expect(calls).toHaveLength(0);
  });

  it("omits deleted Google messages, refuses direct retrieval and prevents replies in unthreaded spaces", async () => {
    const { account } = await link("chat", "google");
    const destination = { account, space_id: googleSpace };
    const deleted = { name: "spaces/one/messages/m", deleteTime: "2026-12-01T00:00:00Z" };
    reply({ messages: [deleted, { name: "spaces/one/messages/other", text: "x".repeat(10001) }] }, deleted, { spaceThreadingState: "UNTHREADED_MESSAGES" });
    const result = await success("list_chat_messages", destination);
    expect(result.items).toMatchObject([{ message_id: "spaces/one/messages/other", truncated: true }]);
    await denied("get_chat_message", { ...destination, message_id: deleted.name }, /deleted/);
    await denied("reply_chat_message", { ...destination, thread_id: "spaces/one/threads/t", text: "Reply" }, /does not support thread replies/);
    expect(methods()).toEqual(["GET", "GET", "GET"]);
  });

  it("never retries a Google Chat post with an empty, malformed or oversized confirmation", async () => {
    const { account } = await link("chat", "google");
    for (const response of [{ status: 204 }, { malformed: true }, { data: { name: "x".repeat(1_000_001) } }]) {
      reply({ name: googleSpace });
      replies.push(response);
      await denied("send_chat_message", { account, space_id: googleSpace, text: "Hello" }, /outcome is uncertain/);
    }
    expect(methods()).toEqual(["GET", "POST", "GET", "POST", "GET", "POST"]);
  });

  it("flags channel result limits and next pages independently and preserves encoded Teams ids", async () => {
    const { account } = await link("chat", "microsoft");
    const teams = { value: [{ id: "first" }] };
    const channel = { id: "group:1", displayName: "Group" };
    reply(teams, { value: [channel, { id: "other" }] }, teams, { value: [channel], "@odata.nextLink": "more" });
    for (const max_results of [1, 10]) {
      expect(await success("list_chat_spaces", { account, kind: "channel", max_results })).toMatchObject({
        truncated: true, items: [{ space_id: "channel:first:group%3A1" }],
      });
    }
  });

  it("rejects malformed Teams destinations and direct chat thread reads without a provider call", async () => {
    const { account } = await link("chat", "microsoft");
    await denied("get_chat_space", { account, space_id: "channel:missing" }, /Invalid Teams space/);
    await denied("get_chat_space", { account, space_id: "chat:" }, /Invalid Teams space/);
    const direct = { account, space_id: "chat:direct", thread_id: "root" };
    await denied("list_chat_messages", direct, /Thread replies are not available/);
    await denied("get_chat_message", { ...direct, message_id: "reply" }, /Thread replies are not available/);
    expect(calls).toHaveLength(0);
  });

  it("reads a Teams channel reply under its parent message and preserves the thread identity", async () => {
    const { account } = await link("chat", "microsoft");
    reply({ id: "child", replyToId: "root", body: { content: "Hello" } });
    const result = await success("get_chat_message", { account, space_id: "channel:team:group", message_id: "child", thread_id: "root" });
    expect(result).toMatchObject({ message_id: "child", thread_id: "root", parent_id: "root" });
    expect(calls[0].url.pathname).toBe("/v1.0/teams/team/channels/group/messages/root/replies/child");
  });

  it("permits a Cliq send with chat and send grants but requires message access for replies", async () => {
    const { alias: account, sub } = await zohoWith([ZOHO_CHAT_SCOPES.chats, ZOHO_CHAT_SCOPES.send]);
    const destination = { account, space_id: cliqSpace, text: "Hello" };
    await denied("send_chat_message", destination, /switched off/);
    await stub().setSwitch(sub, { group: "chat_send" }, true);
    await denied("reply_chat_message", { ...destination, thread_id: "thread" }, /needs_scopes/);
    await denied("list_chat_messages", { account, space_id: cliqSpace }, /needs_scopes/);
    expect(calls).toHaveLength(0);
    reply({ chats: [{ chat_id: "CT_1" }] }, { message_id: "sent" });
    expect(await success("send_chat_message", destination)).toMatchObject({ destination: cliqSpace, message_id: "sent" });
    expect(methods()).toEqual(["GET", "POST"]);
    expect(calls[1].url.pathname).toBe("/api/v2/chats/CT_1/message");
  });

  it("handles Cliq channel discovery, non-text content, oversized text and invalid timestamps", async () => {
    const { account } = await link("chat", "zoho");
    reply({ chats: [{ chat_id: "CT_1", chat_type: "channel" }] },
      { data: [{ id: "one", time: -1, content: {} }, { id: "two", content: "x".repeat(10001) }] });
    expect((await success("list_chat_spaces", { account, kind: "channel" })).items).toMatchObject([{ space_id: cliqSpace, kind: "channel" }]);
    expect(calls[0].url.searchParams.get("type")).toBe("channel");
    const result = await success("list_chat_messages", { account, space_id: cliqSpace, max_results: 2 });
    expect(result).toMatchObject({ truncated: true, items: [{ note: expect.stringContaining("non-text") }, { truncated: true }] });
    expect(result.items[0]).not.toHaveProperty("created");
  });

  it("refuses malformed Cliq message data, wrong message ids and unconfirmed threads without a post", async () => {
    const { account } = await link("chat", "zoho");
    const args = { account, space_id: cliqSpace };
    await denied("list_chat_messages", { ...args, thread_id: "thread" }, /thread filtering/);
    await denied("send_chat_message", { ...args, text: "x".repeat(5001) }, /5000 characters/);
    expect(calls).toHaveLength(0);
    reply({ data: [null] }, { id: "other" }, { chats: [{ chat_id: "CT_1" }] }, { id: "root", thread_information: { chat_id: "wrong" } });
    await denied("list_chat_messages", args, /invalid response/);
    await denied("get_chat_message", { ...args, message_id: "one" }, /different message/);
    await denied("reply_chat_message", { ...args, thread_id: "thread", text: "Reply" }, /thread identity/);
    expect(methods()).toEqual(["GET", "GET", "GET", "GET"]);
  });
});
