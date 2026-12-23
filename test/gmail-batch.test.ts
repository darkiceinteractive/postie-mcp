import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { GmailClient, type TokenCache } from "../src/gmail";
import { parseThreadBatch, threadBatch } from "../src/gmail-batch";
import { budgetedEnv } from "../src/provider-fetch";
import type { Env } from "../src/env";
import { TOOLS } from "../src/tools";
import { fake, fakeResponse, gmailMessage, installFake } from "./fake-google";
import { reset, abortAllDurableObjects } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { seed, stub } from "./helpers";

const email = "a@example.test";
const token = { get: async () => ({ token: `at-rt-${email}`, gen: 1, scope: "" }) } as unknown as TokenCache;
const makeClient = (extra: Partial<Env> = {}) => new GmailClient(extra as Env, token);
const search = TOOLS.find((t) => t.name === "search")!;

beforeAll(installFake);
beforeEach(() => {
  fake.reset();
  fake.mailboxes[email] = Array.from({ length: 10 }, (_, i) => [gmailMessage({ id: `m${i}`, threadId: `t${i}`, from: "b@example.test", to: email, subject: `Subject ${i}`, body: `body ${i}`, messageId: `<m${i}@example.test>` })]);
});

describe("Gmail search metadata batches", () => {
  it("returns the same ordered search rows in bounded batches", async () => {
    const result = await search.handler({ gmail: makeClient(), alias: "a" } as any, { query: "", max_results: 10, include_spam_trash: false, detail: "full" });
    expect((result as any).threads.map((t: any) => [t.thread_id, t.subject, t.snippet])).toEqual(Array.from({ length: 10 }, (_, i) => [`t${i}`, `Subject ${i}`, `body ${i}`]));
    const calls = fake.calls.filter((c) => c.kind === "gmail");
    expect(calls).toHaveLength(3);
    expect(calls[1].path).toBe("batch/gmail/v1");
    expect(calls[2].path).toBe("batch/gmail/v1");
    expect((calls[1].body as string).match(/Content-ID:/g)).toHaveLength(5);
    expect((calls[2].body as string).match(/Content-ID:/g)).toHaveLength(5);
    expect(calls[1].body).toContain("metadataHeaders=Subject&metadataHeaders=From&metadataHeaders=Date");
    expect(calls[1].body).toContain("fields=messages");
  });

  it("propagates an individual error without retrying", async () => {
    await expect(makeClient().getSearchThreads(["t0", "missing"])).rejects.toMatchObject({ status: 404, message: "not found" });
    expect(fake.calls.filter((c) => c.kind === "gmail")).toHaveLength(1);
  });

  it("keeps accounts in separate batches and reports outer errors", async () => {
    const other = "other@example.test";
    fake.mailboxes[other] = fake.mailboxes[email];
    const otherToken = { get: async () => ({ token: `at-rt-${other}`, gen: 1, scope: "" }) } as unknown as TokenCache;
    await Promise.all([makeClient().getSearchThreads(["t0", "t1"]), new GmailClient({} as Env, otherToken).getSearchThreads(["t0", "t1"])]);
    expect(fake.calls.filter((c) => c.kind === "gmail").map((c) => c.auth).sort()).toEqual([email, other].sort());
    fake.gmailDown.add(email);
    await expect(makeClient().getSearchThreads(["t0", "t1"])).rejects.toMatchObject({ status: 500, message: "backend error" });
  });

  it("keeps the shared decoded-byte budget", async () => {
    const budget = { remaining: 50 };
    const client = new GmailClient(budgetedEnv({} as Env, budget), token);
    await expect(client.getSearchThreads(["t0", "t1"])).rejects.toThrow(/response limit/i);
  });

  it("fails closed on a large batch response and suggests reducing max_results", async () => {
    const original = globalThis.fetch;
    let calls = 0;
    globalThis.fetch = async () => {
      calls++;
      return new Response(new Uint8Array(16 * 1024 * 1024 + 1), { headers: { "content-type": "multipart/mixed; boundary=b" } });
    };
    try {
      await expect(makeClient().getSearchThreads(["t0", "t1"])).rejects.toThrow(/smaller max_results/);
      expect(calls).toBe(1);
    } finally { globalThis.fetch = original; }
  });

  it("only splits oversized batches when an individual search has spare calls", async () => {
    const original = globalThis.fetch;
    const urls: string[] = [];
    globalThis.fetch = async (input, init) => {
      const request = new Request(input, init);
      urls.push(new URL(request.url).pathname);
      if (request.method === "POST") return new Response(new Uint8Array(16 * 1024 * 1024 + 1));
      return Response.json({ messages: [{ id: urls.length }] });
    };
    try {
      const result = await makeClient().getSearchThreads(["t0", "t1"], 4);
      expect(result.map(t => t.messages[0].id)).toEqual([2, 3]);
      expect(urls).toEqual(["/batch/gmail/v1", "/gmail/v1/users/me/threads/t0", "/gmail/v1/users/me/threads/t1"]);
      const fanout = new GmailClient({} as Env, token, false);
      await expect(fanout.getSearchThreads(["t0", "t1"], 10)).rejects.toThrow(/smaller max_results/);
      expect(urls).toHaveLength(4);
    } finally { globalThis.fetch = original; }
  });

  it("does not retry authentication, rate limit, or malformed batch responses", async () => {
    const original = globalThis.fetch;
    try {
      for (const status of [401, 429, 200]) {
        let calls = 0;
        globalThis.fetch = async () => {
          calls++;
          return new Response(status === 200 ? "invalid" : JSON.stringify({ error: { message: "refused" } }), { status, headers: { "content-type": status === 200 ? "multipart/mixed; boundary=b" : "application/json" } });
        };
        await expect(makeClient().getSearchThreads(["t0", "t1"])).rejects.toThrow(status === 200 ? /Invalid Gmail batch/ : /refused/);
        expect(calls).toBe(1);
      }
    } finally { globalThis.fetch = original; }
  });

  it("uses single requests for custom bases and rejects unsafe identifiers before dispatch", async () => {
    await makeClient({ GMAIL_API_BASE: "https://gmail.test" }).getSearchThreads(["t0", "t1"]);
    expect(fake.calls.filter((c) => c.kind === "gmail").map((c) => c.method)).toEqual(["GET", "GET"]);
    fake.calls.length = 0;
    await expect(makeClient().getSearchThreads(["t0", "bad/id"])).rejects.toThrow("invalid thread list");
    expect(fake.calls).toHaveLength(0);
  });

  it("routes demo client batches only through the local fake server", async () => {
    const original = globalThis.fetch;
    const destinations: string[] = [];
    globalThis.fetch = async (input, init) => {
      const req = new Request(input, init);
      const url = new URL(req.url);
      destinations.push(url.origin);
      if (url.origin !== "http://127.0.0.1:8792" || !url.pathname.startsWith("/gmail/")) throw new Error("Unexpected demo destination");
      return fakeResponse(new Request(`https://gmail.test${url.pathname.slice(6)}${url.search}`, req));
    };
    try {
      const client = makeClient({ DEMO_MODE: "1", GMAIL_API_BASE: "http://127.0.0.1:8792/gmail" });
      expect(await client.getSearchThreads(["t0", "t1"])).toHaveLength(2);
      expect(destinations).toEqual(["http://127.0.0.1:8792"]);
    } finally { globalThis.fetch = original; }
  });

  it("supports the demo fake batch endpoint", async () => {
    const { body, boundary } = threadBatch(["t0", "t1"]);
    const response = await fakeResponse(new Request("https://gmail.test/batch/gmail/v1", { method: "POST", headers: { authorization: `Bearer at-rt-${email}`, "content-type": `multipart/mixed; boundary=${boundary}` }, body }));
    expect(parseThreadBatch(response.headers.get("content-type"), new TextDecoder().decode(await response.arrayBuffer()), 2)).toHaveLength(2);
  });

  it.each([
    { base: "https://gmail.googleapis.com", demo: false, budget: "30", limit: 5, batched: true },
    { base: "https://gmail.googleapis.com", demo: false, budget: "36", limit: 5, batched: true },
    { base: "https://gmail.test", demo: false, budget: "36", limit: 1, batched: false },
    { base: "http://127.0.0.1:8792/gmail", demo: true, budget: "36", limit: 5, batched: true },
    { base: "http://127.0.0.1:8792/gmail", demo: false, budget: "36", limit: 1, batched: false },
  ])("budgets ten cold searches on $base with demo=$demo and budget=$budget", async ({ base, demo, budget, limit, batched }) => {
    await reset();
    await abortAllDurableObjects();
    const vars = env as unknown as { GMAIL_API_BASE: string; GOOGLE_OAUTH_BASE: string; DEMO_MODE?: string; SUBREQUEST_BUDGET?: string };
    const previous = { ...vars };
    const original = globalThis.fetch;
    vars.GMAIL_API_BASE = base;
    if (demo) vars.GOOGLE_OAUTH_BASE = "http://127.0.0.1:8792/oauth";
    vars.DEMO_MODE = demo ? "1" : undefined;
    vars.SUBREQUEST_BUDGET = budget;
    globalThis.fetch = async (input, init) => {
      const req = new Request(input, init);
      const url = new URL(req.url);
      if (url.origin === "http://127.0.0.1:8792" && url.pathname.startsWith("/gmail/")) {
        return fakeResponse(new Request(`https://gmail.test${url.pathname.slice(6)}${url.search}`, req));
      }
      if (url.origin === "http://127.0.0.1:8792" && url.pathname.startsWith("/oauth/")) {
        return fakeResponse(new Request(`https://oauth.test${url.pathname.slice(6)}${url.search}`, req));
      }
      return original(req);
    };
    try {
      for (let i = 0; i < 10; i++) {
        const address = `u${i}@example.test`;
        await seed(address);
        fake.mailboxes[address] = Array.from({ length: 10 }, (_, n) => [gmailMessage({ id: `m${n}`, threadId: `t${n}`, from: "b@example.test", to: address, subject: "Hello", body: "body", messageId: `<m${n}@example.test>` })]);
      }
      const response = await stub().callTool("search", { account: "all", query: "", max_results: 25 }, "https://example.test");
      expect(response.ok).toBe(true);
      const result = JSON.parse(response.text);
      expect(result.errors).toEqual([]);
      expect(result.limited_to).toBe(limit);
      expect(result.results).toHaveLength(10);
      expect(result.results.every((r: any) => r.threads.length === limit)).toBe(true);
      expect(fake.calls.filter((c) => c.kind === "token")).toHaveLength(10);
      expect(fake.calls.filter((c) => c.kind === "gmail")).toHaveLength(20);
      expect(fake.calls.filter((c) => c.kind === "gmail" && c.path === "batch/gmail/v1")).toHaveLength(batched ? 10 : 0);
      expect(fake.calls.length).toBe(30);
    } finally {
      vars.GMAIL_API_BASE = previous.GMAIL_API_BASE;
      vars.GOOGLE_OAUTH_BASE = previous.GOOGLE_OAUTH_BASE;
      vars.DEMO_MODE = previous.DEMO_MODE;
      vars.SUBREQUEST_BUDGET = previous.SUBREQUEST_BUDGET;
      globalThis.fetch = original;
    }
  });

  it("rejects malformed, truncated, mismatched and invalid JSON responses", () => {
    const part = (id: number, value = "{}") => `--b\r\nContent-Type: application/http\r\nContent-ID: <response-${id}>\r\n\r\nHTTP/1.1 200 OK\r\nContent-Type: application/json\r\n\r\n${value}\r\n`;
    const valid = `${part(0)}${part(1)}--b--\r\n`;
    expect(parseThreadBatch('multipart/mixed; boundary="b"', valid, 2)).toHaveLength(2);
    for (const [type, body] of [["application/json", valid], ["multipart/mixed; boundary=b", part(0)], ["multipart/mixed; boundary=b", `${part(1)}${part(0)}--b--\r\n`], ["multipart/mixed; boundary=b", `${part(0, "oops")}${part(1)}--b--\r\n`]]) {
      expect(() => parseThreadBatch(type, body, 2)).toThrow(/Invalid Gmail batch response/);
    }
  });
});
