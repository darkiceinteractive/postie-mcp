import { providerFetch, validTransferUrl } from "../src/provider-fetch";
import { reset, abortAllDurableObjects } from "cloudflare:test";
import { env, exports } from "cloudflare:workers";
import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { fake, fakeResponse } from "./fake-google";
import { msFake } from "./fake-microsoft";
import { health } from "../scripts/health.mjs";
import { seedDemoData } from "./demo-data";

const vars = env as unknown as Record<string, string>;
const demo = {
  DEMO_MODE: "1", OWNER_EMAILS: "owner@example.test", GOOGLE_CLIENT_ID: "test-client.apps.googleusercontent.com",
  MICROSOFT_CLIENT_ID: "11111111-2222-3333-4444-555555555555", MICROSOFT_CLIENT_SECRET: "fake-entra-secret-value",
  PUBLIC_URL: "http://127.0.0.1:8791", GMAIL_API_BASE: "http://127.0.0.1:8792/gmail",
  GOOGLE_API_BASE: "http://127.0.0.1:8792/gapi", GOOGLE_OAUTH_BASE: "http://127.0.0.1:8792/oauth",
  GOOGLE_AUTH_URL: "http://127.0.0.1:8792/auth", MICROSOFT_LOGIN_BASE: "http://127.0.0.1:8792/mslogin",
  GRAPH_API_BASE: "http://127.0.0.1:8792/graph",
  CHAT_API_BASE: "http://127.0.0.1:8792/chat",
};
const saved = Object.fromEntries(Object.keys(demo).map((key) => [key, vars[key]]));
const originalFetch = globalThis.fetch;
const send: typeof fetch = (input, init) => {
  const request = new Request(input, init);
  if (!request.headers.has("host")) request.headers.set("host", new URL(request.url).host);
  return exports.default.fetch(request);
};

beforeAll(() => {
  Object.assign(vars, demo);
  globalThis.fetch = async (input, init) => {
    const request = new Request(input, init);
    const url = new URL(request.url);
    const [, kind, ...parts] = url.pathname.split("/");
    const hosts: Record<string, string> = { gmail: "https://gmail.test", gapi: "https://gapi.test", oauth: "https://oauth.test", mslogin: "https://mslogin.test", graph: "https://graph.test", chat: "https://chat.googleapis.com" };
    if (url.hostname !== "127.0.0.1" || url.port !== "8792" || !hosts[kind]) throw new Error(`Unexpected provider request: ${url}`);
    const path = `/${parts.join("/")}`;
    const host = kind === "gapi" && /^\/(?:upload\/)?drive\/v3\//.test(path) ? "https://www.googleapis.com" : hosts[kind];
    return fakeResponse(new Request(`${host}${path}${url.search}`, request));
  };
});
beforeEach(async () => { fake.reset(); msFake.reset(); seedDemoData(); await reset(); await abortAllDurableObjects(); Object.assign(vars, demo); });
afterAll(() => { globalThis.fetch = originalFetch; for (const [key, value] of Object.entries(saved)) if (value === undefined) delete vars[key]; else vars[key] = value; });

describe("local demo", () => {
  it("keeps the release test ports separate from the interactive demo", async () => {
    expect((await send("http://127.0.0.1:18791/api/state")).status).toBe(403);
    expect(() => providerFetch(demo, "http://127.0.0.1:18792/graph")).toThrow(/local fake server/);
  });

  it("runs every health check against both fake providers", async () => {
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(200);
    const lines: string[] = [];
    const state = await send("http://127.0.0.1:8791/api/state");
    expect(await state.json()).toMatchObject({ demo: true });
    const failures = await health(send, "http://127.0.0.1:8791", (line) => lines.push(line));
    expect(failures, lines.join("\n")).toBe(0);
    expect(lines).toHaveLength(21);
    expect(lines.every((line) => line.startsWith("PASS "))).toBe(true);
    for (const provider of ["google", "microsoft"]) for (const area of ["chat", "sheets", "slides", "docs"]) {
      expect(lines.some((line) => line.startsWith(`PASS ${provider} ${area} `))).toBe(true);
    }
  });

  it("rejects non-local requests and non-fake client IDs", async () => {
    expect((await send("https://example.com/__demo/setup", { method: "POST" })).status).toBe(403);
    vars.GOOGLE_CLIENT_ID = "real-client";
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(403);
    vars.GOOGLE_CLIENT_ID = demo.GOOGLE_CLIENT_ID;
    vars.MICROSOFT_CLIENT_ID = "real-client";
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(403);
  });

  it("rejects cross-origin requests before every demo bypass and disables event delivery", async () => {
    for (const path of ["/__demo/setup", "/mcp", "/api/state", "/api/accounts/demo-google/switch"]) {
      const response = await send(`http://127.0.0.1:8791${path}`, { method: "POST", headers: { origin: "https://attacker.example", "content-type": "application/json" }, body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "events/subscribe", params: { delivery: { mode: "webhook", url: "https://attacker.example/hook" } } }) });
      expect(response.status).toBe(403);
    }
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(200);
    const response = await send("http://127.0.0.1:8791/mcp", { method: "POST", headers: { origin: "http://127.0.0.1:8791", "content-type": "application/json" }, body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "events/subscribe", params: { delivery: { mode: "webhook", url: "https://attacker.example/hook" } } }) });
    expect(await response.json()).toMatchObject({ error: { code: -32601 } });
    expect((await send("http://127.0.0.1:8791/api/state", { headers: { host: "attacker.example:8791" } })).status).toBe(403);
    expect((await send("http://127.0.0.1:8791/api/state", { headers: { "sec-fetch-site": "cross-site" } })).status).toBe(403);
  });

  it("restricts provider calls and transfer targets to the fake server", async () => {
    const local = "http://127.0.0.1:8792";
    const external = new URL("https://transfer.example.test/download/file");
    expect(() => providerFetch(demo, external)).toThrow(/local fake server/);
    expect(validTransferUrl(true, external, "download")).toBe(false);
    expect(validTransferUrl(false, external, "download")).toBe(true);
    expect(validTransferUrl(false, new URL(local + "/upload/session/1"), "upload")).toBe(false);
    expect(validTransferUrl(true, new URL(local + "/upload/session/1"), "upload")).toBe(true);
    expect(validTransferUrl(true, new URL(local + "/download/item"), "download")).toBe(true);
    expect(validTransferUrl(true, new URL(local + "/download/item"), "upload")).toBe(false);
    expect(validTransferUrl(true, new URL(local + "/download/../graph"), "download")).toBe(false);
    const previous = globalThis.fetch;
    try {
      globalThis.fetch = async (_url, init) => new Response(null, { status: init?.redirect === "manual" ? 302 : 500 });
      expect((await providerFetch(demo, local + "/gmail", { redirect: "follow" })).status).toBe(302);
    } finally { globalThis.fetch = previous; }
  });

  it("blocks sign-in and every provider callback in demo", async () => {
    for (const path of ["/authorize", "/login", "/login/callback", "/google/callback", "/microsoft/callback", "/zoho/callback"]) {
      expect((await send("http://127.0.0.1:8791" + path)).status, path).toBe(404);
    }
    vars.CHAT_API_BASE = "https://chat.example.test";
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(403);
  });

  it("refuses non-local fake endpoints", async () => {
    vars.GRAPH_API_BASE = "https://example.com/graph";
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(403);
  });

  it("does not bypass sign-in when demo mode is off", async () => {
    vars.DEMO_MODE = "";
    expect((await send("http://127.0.0.1:8791/api/state")).status).toBe(401);
  });

  it("reports failures and continues remaining checks", async () => {
    const lines: string[] = [];
    expect(await health(async () => new Response("down", { status: 503 }), "http://127.0.0.1:8791", (line) => lines.push(line))).toBe(21);
    expect(lines).toHaveLength(21);
    expect(lines.every((line) => line.startsWith("FAIL "))).toBe(true);
  });

  it("bounds health responses and sanitizes error output", async () => {
    const oversized: string[] = [];
    expect(await health(async () => new Response("x".repeat(1_000_001)), "http://127.0.0.1:8791", (line) => oversized.push(line))).toBe(21);
    expect(oversized.every((line) => line.includes("size limit"))).toBe(true);
    const lines: string[] = [];
    await health(async () => new Response(JSON.stringify({ error: { message: `bad\n${"x".repeat(1000)}` } })), "http://127.0.0.1:8791", (line) => lines.push(line));
    expect(lines).toHaveLength(21);
    expect(lines.every((line) => !/[\r\n]/.test(line) && line.length < 220)).toBe(true);
  });

  it("times out stalled health requests and continues", async () => {
    vi.useFakeTimers();
    try {
      const lines: string[] = [];
      const result = health(() => new Promise(() => {}), "http://127.0.0.1:8791", (line) => lines.push(line));
      await vi.advanceTimersByTimeAsync(64_000);
      expect(await result).toBe(21);
      expect(lines).toHaveLength(21);
      expect(lines.every((line) => line.includes("timed out"))).toBe(true);
    } finally { vi.useRealTimers(); }
  });
});
