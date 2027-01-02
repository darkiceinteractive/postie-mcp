// What the server writes to its log: one line for each tool call, and nothing private in any line.
import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { CALENDAR_SCOPES, ZOHO_CALENDAR_SCOPES } from "../src/calendar-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { ZOHO_BASE_SCOPES } from "../src/zoho";
import { fake, gmailMessage, installFake, OWNER } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_FOLDER_IDS } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { authorize, bearer, go, ORIGIN, rpc, send, uiLogin } from "./mcp-client";
import { ALL_SCOPES } from "./scopes";

const BASE = "https://example.com";
const G = "ada@example.test";
const MS = "ms@example.test";
const FIELDS = ["tool", "provider", "outcome", "duration_ms", "provider_calls", "error_class"];

// Everything written to the console, by level.
let written: { level: string; text: string }[] = [];
const toolLines = () => written.filter((w) => w.text.startsWith("{")).map((w) => JSON.parse(w.text) as Record<string, unknown>);
const errors = () => written.filter((w) => w.level === "error").map((w) => w.text);

let realFetch: typeof fetch;
let sent = 0;
// Answers in place of the fakes when it returns something.
let answer: ((req: Request) => Promise<Response | undefined> | Response | undefined) | undefined;

beforeAll(installFake);
beforeEach(async () => {
  realFetch = globalThis.fetch;
  answer = undefined;
  fake.reset();
  msFake.reset();
  await reset();
  await abortAllDurableObjects();
  globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const req = new Request(input, init);
    sent++;
    return (await answer?.(req)) ?? realFetch(req);
  };
  for (const level of ["log", "info", "warn", "error", "debug"] as const) {
    vi.spyOn(console, level).mockImplementation((...parts: unknown[]) => {
      written.push({ level, text: parts.map((p) => (typeof p === "string" ? p : p instanceof Error ? String(p.stack) : JSON.stringify(p))).join(" ") });
    });
  }
  sent = 0;
  written = [];
});
afterEach(() => {
  vi.restoreAllMocks();
  globalThis.fetch = realFetch;
});

const call = (name: string, args: Record<string, unknown> = {}) => stub().callTool(name, args, BASE);
const google = async (email = G) => {
  const account = await seed(email);
  fake.mailboxes[email] = [[gmailMessage({ id: "m1", threadId: "t1", from: "bob@example.test", to: email, subject: "Hello", body: "x", messageId: "<m1@example.test>" })]];
  return account;
};
const microsoft = async () => {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  return stub().upsertAccount({ sub: `ms:id-${MS}`, email: MS, refreshToken: `msrt-${MS}`, scopes: [...MS_BASE_SCOPES], provider: "microsoft" });
};
const draft = async () => {
  await stub().setSwitch(`ms:id-${MS}`, { group: "send" }, true);
  msFake.mailboxes[MS] = [msMessage({ id: "d1", conv: "c9", from: MS, to: "bob@example.test", subject: "Hi", body: "x", folder: "drafts", isDraft: true })];
};
const wait = (ms: number) => new Promise((done) => setTimeout(done, ms));
const timedOut = () => Promise.reject(new DOMException("Provider request timed out", "TimeoutError"));
/** The only line written, which must have the fixed fields in their order. */
const only = () => {
  const lines = toolLines();
  expect(written, JSON.stringify(written)).toHaveLength(1);
  expect(Object.keys(lines[0])).toEqual(FIELDS);
  expect(Number.isInteger(lines[0].duration_ms) && (lines[0].duration_ms as number) >= 0).toBe(true);
  const { duration_ms: _, ...rest } = lines[0];
  return rest;
};

describe("the line of a tool call", () => {
  it("has exactly the fixed fields for a success, and counts the token request", async () => {
    await google();
    expect((await call("get_thread", { account: "ada", thread_id: "t1" })).ok).toBe(true);
    expect(only()).toEqual({ tool: "get_thread", provider: "google", outcome: "ok", provider_calls: 2, error_class: null });
    expect(sent).toBe(2);
    // The token is cached now, so the same call costs one request.
    written = [];
    await call("get_thread", { account: "ada", thread_id: "t1" });
    expect(only()).toMatchObject({ provider_calls: 1 });
  });

  it("has exactly the fixed fields for a refusal", async () => {
    const a = await google();
    await stub().setSwitch(a.sub, { tool: "search" }, false);
    expect((await call("search", { account: "ada", query: "x" })).ok).toBe(false);
    expect(only()).toEqual({ tool: "search", provider: "google", outcome: "refused", provider_calls: 0, error_class: "refused" });
  });

  it("has exactly the fixed fields for a provider error", async () => {
    await google();
    fake.gmailDown.add(G);
    expect((await call("get_thread", { account: "ada", thread_id: "t1" })).ok).toBe(false);
    expect(only()).toEqual({ tool: "get_thread", provider: "google", outcome: "error", provider_calls: 2, error_class: "http_500" });
  });

  it("has exactly the fixed fields for a timeout", async () => {
    await google();
    answer = (req) => (req.url.includes("gmail.test") ? timedOut() : undefined);
    expect((await call("get_thread", { account: "ada", thread_id: "t1" })).text).toContain("Provider timed out");
    expect(only()).toEqual({ tool: "get_thread", provider: "google", outcome: "timeout", provider_calls: 2, error_class: "timeout" });
  });

  it.each([
    ["a timeout", timedOut, "timeout", "timeout"],
    ["a 503", () => new Response("unavailable", { status: 503 }), "error", "http_503"],
    ["a lost connection", () => Promise.reject(new TypeError("Network connection lost.")), "error", "network_error"],
  ])("still says what the provider did when the tool words %s itself", async (_what, reply, outcome, error_class) => {
    await microsoft();
    await draft();
    answer = (req) => (req.url.endsWith("/send") ? reply() : undefined);
    expect((await call("send_draft", { account: "ms", draft_id: "d1" })).text).toContain("The mail may have been sent");
    expect(only()).toMatchObject({ tool: "send_draft", provider: "microsoft", outcome, error_class });
  });

  it("still says what the provider did when one calendar failed and another answered after it", async () => {
    await seed(G, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read, CALENDAR_SCOPES.events] });
    fake.calendars[G] = ["first", "second"].map((id) => ({ id, summary: id, accessRole: "owner", timeZone: "UTC", events: [] }));
    answer = async (req) => {
      // The second calendar answers while the body of the first one's refusal is still on its way.
      if (req.url.includes("/calendars/first/")) return new Response(new ReadableStream({ async pull(c) { await wait(60); c.close(); } }), { status: 503 });
      if (req.url.includes("/calendars/second/")) await wait(20);
      return undefined;
    };
    expect((await call("list_events", { account: "ada", start: "2026-12-01T00:00:00Z", end: "2026-12-08T00:00:00Z" })).text).toContain("Google Calendar error 503");
    expect(only()).toEqual({ tool: "list_events", provider: "google", outcome: "error", provider_calls: 4, error_class: "http_503" });
  });

  it("calls an error that Zoho Calendar sent with HTTP 200 a bad response", async () => {
    await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
    await stub().upsertAccount({ sub: "zoho:au:8200001", email: "zed@example.test", provider: "zoho", refreshToken: "zrt-zed@example.test", scopes: [...ZOHO_BASE_SCOPES, ...Object.values(ZOHO_CALENDAR_SCOPES)], meta: { dc: "au", accountId: "1", folders: ZOHO_FOLDER_IDS } });
    answer = (req) => (new URL(req.url).host.startsWith("calendar.zoho") ? Response.json({ error: [{ message: "internal" }] }) : undefined);
    expect((await call("list_calendars", { account: "zed" })).text).toContain("Zoho Calendar could not read");
    expect(only()).toMatchObject({ tool: "list_calendars", provider: "zoho", outcome: "error", error_class: "bad_response" });
  });

  it("calls an answer that is not JSON a bad response", async () => {
    await google();
    answer = (req) => (req.url.includes("gmail.test") ? new Response("<html>busy</html>") : undefined);
    expect((await call("get_thread", { account: "ada", thread_id: "t1" })).ok).toBe(false);
    expect(only()).toEqual({ tool: "get_thread", provider: "google", outcome: "error", provider_calls: 2, error_class: "bad_response" });
    answer = (req) => (req.url.includes("gmail.test") ? new Response("<html>busy</html>", { status: 503 }) : undefined);
    written = [];
    await call("get_thread", { account: "ada", thread_id: "t1" });
    expect(only()).toMatchObject({ error_class: "http_503" });
  });

  it.each([
    ["before an answer", () => Promise.reject(new TypeError("Network connection lost."))],
    ["part way through an answer", () => new Response(new ReadableStream({ start(c) { c.enqueue(new TextEncoder().encode("{")); }, pull(c) { c.error(new TypeError("Network connection lost.")); } }))],
  ])("blames the network for every call that waited on a token request lost %s", async (_when, lost) => {
    await google();
    answer = async (req) => {
      if (req.url !== "https://oauth.test/token") return undefined;
      await wait(50);
      return lost();
    };
    await Promise.all([1, 2].map(() => call("get_thread", { account: "ada", thread_id: "t1" })));
    expect(toolLines().map((l) => [l.outcome, l.provider_calls, l.error_class]).sort()).toEqual([["error", 0, "network_error"], ["error", 1, "network_error"]]);
  });

  it("tells a dead sign-in, refused app details and a failed token request apart", async () => {
    await google();
    const token = (status: number, error: string) => { answer = (req) => (req.url === "https://oauth.test/token" ? Response.json({ error, error_description: error }, { status }) : undefined); };
    const line = async () => { written = []; await call("get_thread", { account: "ada", thread_id: "t1" }); return only(); };
    token(401, "invalid_client");
    expect(await line()).toMatchObject({ outcome: "error", provider_calls: 1, error_class: "invalid_client" });
    token(500, "backend_error");
    expect(await line()).toMatchObject({ outcome: "error", provider_calls: 1, error_class: "token_error" });
    token(400, "invalid_grant");
    expect(await line()).toMatchObject({ outcome: "error", provider_calls: 1, error_class: "reauth_needed" });
  });

  it("is written once for a call without an account, with no provider", async () => {
    await google();
    for (const tool of ["list_accounts", "postie_status"]) {
      written = [];
      expect((await call(tool)).ok).toBe(true);
      expect(only()).toEqual({ tool, provider: null, outcome: "ok", provider_calls: 0, error_class: null });
    }
  });

  it("is written once for check_new_mail and find_person", async () => {
    const a = await google();
    for (const [tool, args] of [["check_new_mail", { account: "ada", since_minutes: 5 }], ["find_person", { name: "Bob", account: "ada", area: "mail" }]] as const) {
      written = [];
      sent = 0;
      expect((await call(tool, args)).ok).toBe(true);
      expect(only()).toEqual({ tool, provider: "google", outcome: "ok", provider_calls: sent, error_class: null });
      expect(sent).toBeGreaterThan(0);
    }
    await stub().setSwitch(a.sub, { tool: "check_new_mail" }, false);
    written = [];
    await call("check_new_mail", { account: "ada" });
    expect(only()).toEqual({ tool: "check_new_mail", provider: "google", outcome: "refused", provider_calls: 0, error_class: "refused" });
  });

  it("keeps the counts of calls that run at the same time apart", async () => {
    await google();
    await google("eve@example.test");
    await Promise.all([call("get_thread", { account: "ada", thread_id: "t1" }), call("get_thread", { account: "eve", thread_id: "t1" }), call("list_accounts")]);
    expect(toolLines().map((l) => [l.tool, l.provider_calls]).sort()).toEqual([["get_thread", 2], ["get_thread", 2], ["list_accounts", 0]]);
  });
});

describe('the line of a call on account "all"', () => {
  const search = async () => { written = []; sent = 0; await call("search", { account: "all", query: "hello" }); return only(); };

  it("names the provider when there is one, and says multiple when there are more", async () => {
    await google();
    expect(await search()).toEqual({ tool: "search", provider: "google", outcome: "ok", provider_calls: sent, error_class: null });
    const m = await microsoft();
    expect(await search()).toEqual({ tool: "search", provider: "multiple", outcome: "ok", provider_calls: sent, error_class: null });
    // An account that is switched off is not asked, so its provider does not count and the call has not failed.
    await stub().setSwitch(m.sub, { group: "read" }, false);
    expect(await search()).toMatchObject({ provider: "google", outcome: "ok", error_class: null });
  });

  it("says partial when some accounts failed, and gives the failure when all did", async () => {
    await google();
    await microsoft();
    fake.gmailDown.add(G);
    expect(await search()).toEqual({ tool: "search", provider: "multiple", outcome: "partial", provider_calls: sent, error_class: "http_500" });
    answer = (req) => (req.url.startsWith("https://graph.test") ? timedOut() : undefined);
    expect(await search()).toMatchObject({ provider: "multiple", outcome: "error", error_class: "http_500" });
  });

  it("is the same for a list of accounts", async () => {
    for (const email of [G, "bo@example.test"]) {
      await seed(email, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
      fake.calendars[email] = [{ id: email, summary: "Main", primary: true, accessRole: "owner", timeZone: "UTC", events: [] }];
    }
    const free = async () => {
      written = [];
      sent = 0;
      await call("find_free_time", { account: [G, "bo@example.test"], start: "2026-12-15T08:00:00Z", end: "2026-12-15T18:00:00Z", duration_minutes: 30 });
      return only();
    };
    expect(await free()).toEqual({ tool: "find_free_time", provider: "google", outcome: "ok", provider_calls: sent, error_class: null });
    answer = (req) => (/freeBusy|\/events/.test(req.url) ? new Response("{}", { status: 503 }) : undefined);
    expect(await free()).toMatchObject({ provider: "google", outcome: "error", error_class: "http_503" });
  });

  it("is a refusal with no provider when no account may be used", async () => {
    const a = await google();
    await stub().setSwitch(a.sub, { group: "read" }, false);
    expect(await search()).toEqual({ tool: "search", provider: null, outcome: "refused", provider_calls: 0, error_class: "refused" });
  });
});

describe("a call refused before it reaches a tool", () => {
  const SECRET = "private-words-7731";

  it.each([
    ["wrong arguments", "/mcp", "search", { account: "ada", query: 5, extra: SECRET }, "search", "invalid_arguments"],
    ["a tool that does not exist", "/mcp", SECRET, {}, "unknown", "unknown_tool"],
    ["a tool of another area", "/mcp/calendar", "search", { account: "ada", query: SECRET }, "search", "unknown_tool"],
    ["an empty name", "/mcp", "", {}, "unknown", "unknown_tool"],
    ["null for arguments", "/mcp", "list_accounts", null, "list_accounts", "invalid_arguments"],
  ])("is logged once for %s", async (_what, path, name, args, tool, error_class) => {
    await google();
    const token = await bearer();
    written = [];
    const { body } = await rpc(token, "tools/call", { name, arguments: args }, path);
    expect(body.error ?? body.result?.isError).toBeTruthy();
    expect(only()).toEqual({ tool, provider: null, outcome: "refused", provider_calls: 0, error_class });
  });

  it("is logged once when the hub refuses it", async () => {
    await google();
    for (const [name, args, tool, error_class] of [
      [SECRET, {}, "unknown", "unknown_tool"],
      ["search", { account: SECRET, query: "x" }, "search", "refused"],
      ["search", { account: "ada", query: 5 }, "search", "invalid_arguments"],
      ["find_person", { [SECRET]: 1 }, "find_person", "invalid_arguments"],
    ] as const) {
      written = [];
      expect((await call(name, args)).ok).toBe(false);
      expect(only()).toEqual({ tool, provider: null, outcome: "refused", provider_calls: 0, error_class });
    }
  });

  it("writes one line for a call that arrives over MCP and runs, and none for other requests", async () => {
    await google();
    const token = await bearer();
    written = [];
    await rpc(token, "tools/list");
    expect(written).toEqual([]);
    const { body } = await rpc(token, "tools/call", { name: "get_thread", arguments: { account: "ada", thread_id: "t1" } });
    expect(body.result.isError).toBe(false);
    expect(only()).toMatchObject({ tool: "get_thread", outcome: "ok" });
  });
});

describe("an unexpected failure", () => {
  it("shows in the line of the call by its class and not by its message", async () => {
    await google();
    await runInDurableObject(stub(), (hub) => { vi.spyOn(hub as any, "apiClients").mockImplementation(() => { throw new RangeError(`broken for ${G}`); }); });
    expect((await call("get_thread", { account: "ada", thread_id: "t1" })).text).toBe("Unexpected error");
    expect(only()).toEqual({ tool: "get_thread", provider: "google", outcome: "error", provider_calls: 0, error_class: "RangeError" });
  });

  it("is logged once when the Hub itself fails, and still reaches the client as an error", async () => {
    await google();
    const token = await bearer();
    await runInDurableObject(stub(), (hub) => { vi.spyOn(hub as any, "signedInFromHere").mockImplementation(() => { throw new RangeError(`broken for ${G}`); }); });
    written = [];
    const { body } = await rpc(token, "tools/call", { name: "get_thread", arguments: { account: "ada", thread_id: "t1" } });
    expect(body.error ?? body.result?.isError).toBeTruthy();
    expect(only()).toEqual({ tool: "get_thread", provider: null, outcome: "error", provider_calls: 0, error_class: "RangeError" });
  });

  it("is not hidden by a refusal on another account", async () => {
    await google();
    await google("eve@example.test");
    await runInDurableObject(stub(), (hub) => {
      const real = (hub as any).apiClients;
      vi.spyOn(hub as any, "apiClients").mockImplementation(function (this: unknown, ...a: any[]) {
        if (a[0].email === G) throw new TypeError("x");
        fake.unauthorized.add("eve@example.test");
        return real.apply(hub, a);
      });
    });
    await call("search", { account: "all", query: "hello" });
    expect(only()).toMatchObject({ outcome: "error", error_class: "TypeError" });
  });

  it("is logged by its class when it happens while polling for events", async () => {
    await google();
    const from = (await stub().pollEvents({ name: "email.received", arguments: {}, cursor: null })) as unknown as { result: { cursor: string } };
    answer = () => Promise.reject(new TypeError(`lost ${G}`));
    written = [];
    await stub().pollEvents({ name: "email.received", arguments: {}, cursor: from.result.cursor });
    expect(written.map((w) => w.text)).toEqual(["events failure network_error"]);
  });
});

describe("a refused change on the accounts page", () => {
  const change = async (sub: string, body: string, path = "switch", method = "POST") => {
    const { jar } = await uiLogin(OWNER);
    written = [];
    const res = await go(jar, `/api/accounts/${encodeURIComponent(sub)}${path && `/${path}`}`, { method, headers: { origin: ORIGIN, "content-type": "application/json" }, body });
    return { status: res.status, body: await res.json() };
  };

  it("is answered, not thrown, so the runtime records no failure and the input is not logged", async () => {
    const a = await google();
    // A thrown error would cross from the Hub to the Worker, which the runtime logs as uncaught.
    expect(await stub().setSwitch(a.sub, { group: "private-group" as never }, true)).toEqual({ error: "Unknown group" });
    for (const [sub, body, error] of [
      [a.sub, '{"group":"private-group","on":true}', "Unknown group"],
      [a.sub, '{"group":"__proto__","on":true}', "Unknown group"],
      [a.sub, '{"tool":"private-tool","on":true}', "Unknown tool"],
      ["private-sub", '{"group":"send","on":true}', "No such account"],
    ]) {
      expect(await change(sub, body)).toEqual({ status: 400, body: { error } });
      expect(written).toEqual([]);
    }
    expect(await change("private-sub", "{}", "", "DELETE")).toEqual({ status: 400, body: { error: "No such account" } });
    expect(written).toEqual([]);
    expect(await stub().listAccounts()).toEqual([a]);
  });

  it("leaves a genuine failure visible by its class", async () => {
    const a = await google();
    // Saved switches that cannot be read. The parser quotes what it was given in its message.
    await runInDurableObject(stub(), (_hub, state) => { state.storage.sql.exec("UPDATE accounts SET group_switches = ? WHERE sub = ?", G, a.sub); });
    expect((await change(a.sub, '{"group":"send","on":true}')).status).toBe(400);
    expect(errors()).toEqual(["account change failed SyntaxError"]);
  });
});

describe("no log line holds anything private", () => {
  const PRIVATE = ["ada@", "ms@example", "example.test", "private-words-7731", "provider-said-4410", "rt-", "code-9"];
  const clean = () => {
    expect(written.length).toBeGreaterThan(0);
    for (const { text } of written) for (const p of PRIVATE) expect(text).not.toContain(p);
  };
  const said = `provider-said-4410 about ${G}`;
  const words = "private-words-7731";

  it("for tool calls that work, are refused, fail at the provider or time out", async () => {
    await google();
    await microsoft();
    await draft();
    const args = [
      ["search", { account: G, query: words }],
      ["search", { account: "all", query: words }],
      ["search", { account: words, query: words }],
      ["get_thread", { account: "ada", thread_id: words }],
      ["create_draft", { account: "ada", to: [`${words}@example.test`], subject: words, body: words }],
      ["create_draft", { account: "ada", to: [words], subject: words, body: words }],
      ["send_draft", { account: "ms", draft_id: "d1" }],
      ["check_new_mail", { account: "all", since_minutes: 5 }],
      ["check_new_mail", { account: "ada", cursor: words }],
      ["find_person", { name: words, email: G }],
      ["find_person", { name: words, [words]: words }],
      [words, { [words]: words }],
      ["search", { account: "ada", query: "x", [words]: words }],
    ] as const;
    const replies: (typeof answer)[] = [
      undefined,
      () => Response.json({ error: { message: said, errors: [{ reason: said }], code: said }, error_description: said }, { status: 403 }),
      () => Response.json({ error: said, error_description: said }, { status: 400 }),
      () => new Response(said, { status: 502 }),
      () => new Response(said),
      () => Promise.reject(new Error(said)),
      () => Promise.reject(new DOMException(said, "TimeoutError")),
      () => Promise.reject(Object.assign(new Error(said), { name: said })),
    ];
    for (const reply of replies) {
      answer = reply;
      written = [];
      for (const [name, a] of args) await call(name, a);
      expect(toolLines()).toHaveLength(args.length);
      expect(written).toHaveLength(args.length);
      for (const line of toolLines()) expect(Object.keys(line)).toEqual(FIELDS);
      clean();
    }
  });

  it("for failures outside tool calls", async () => {
    await google();
    await microsoft();
    const crypt = () => vi.spyOn(crypto.subtle, "encrypt").mockRejectedValue(new Error(said));

    // Linking an account.
    answer = (req) => (req.url.includes("mslogin.test") ? Promise.reject(new Error(said)) : undefined);
    expect(await stub().linkMicrosoft("code-9", "https://example.test/cb", [])).toEqual({ error: "failed" });
    await stub().saveZohoClient(`1000.${"A".repeat(30)}`, "b".repeat(42));
    answer = () => Promise.reject(new Error(said));
    expect(await stub().linkZoho("code-9", "https://example.test/cb", [], "us")).toEqual({ error: "failed" });

    // A new refresh token that cannot be sealed.
    answer = undefined;
    msFake.rotate = true;
    const sealing = crypt();
    await call("search", { account: "ms", query: "x" });
    sealing.mockRestore();

    // Events, and the sign-ins behind a token request.
    await runInDurableObject(stub(), async (hub) => {
      const broken = vi.spyOn(hub as any, "eventAccounts").mockImplementation(() => { throw new Error(said); });
      await hub.pollEvents({ name: "email.received", arguments: {}, cursor: null });
      broken.mockRestore();
      vi.spyOn(hub as any, "endLostClients").mockRejectedValue(new Error(said));
      vi.spyOn(hub as any, "subRows").mockReturnValue([{ id: "sub_1" }]);
      vi.spyOn(hub as any, "runSubscription").mockRejectedValue(new Error(said));
      await hub.runEvents();
    });
    const grant = await authorize();
    const kv = vi.spyOn(env.OAUTH_KV, "get").mockRejectedValue(new Error(said));
    await send("/oauth/token", { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ token: grant.refresh_token, client_id: grant.client_id }) }).catch(() => {});
    kv.mockRestore();

    expect(errors()).toEqual([
      "microsoft link failure network_error",
      "zoho link failure network_error",
      "could not store a rotated refresh token Error",
      "events failure Error",
      "sign-ins of webhook clients not checked Error",
      "event subscription round failed sub_1 Error",
      "webhooks of a client not checked Error",
    ]);
    clean();
  });

  it("for sign-in requests that are refused", async () => {
    const form = (body: string) => send("/oauth/token", { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body });
    const repeated = await form(`${words}=1&${words}=2`);
    expect(repeated.status).toBe(400);
    expect(await repeated.json()).toMatchObject({ error: "invalid_request" });
    const { res, body } = await rpc(words, "tools/list");
    expect(res.status).toBe(401);
    expect(body).toMatchObject({ error: "invalid_token" });
    expect(res.headers.get("www-authenticate")).toContain("resource_metadata");
    expect(written).toEqual([
      { level: "warn", text: "sign-in request refused invalid_request" },
      { level: "warn", text: "sign-in request refused invalid_token" },
    ]);
    clean();
  });
});
