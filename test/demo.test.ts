import { reset, abortAllDurableObjects } from "cloudflare:test";
import { env, exports } from "cloudflare:workers";
import { afterAll, beforeAll, beforeEach, describe, expect, it } from "vitest";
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
    const hosts: Record<string, string> = { gmail: "https://gmail.test", gapi: "https://gapi.test", oauth: "https://oauth.test", mslogin: "https://mslogin.test", graph: "https://graph.test" };
    if (url.hostname !== "127.0.0.1" || url.port !== "8792" || !hosts[kind]) throw new Error(`Unexpected provider request: ${url}`);
    const path = `/${parts.join("/")}`;
    const host = kind === "gapi" && /^\/(?:upload\/)?drive\/v3\//.test(path) ? "https://www.googleapis.com" : hosts[kind];
    return fakeResponse(new Request(`${host}${path}${url.search}`, request));
  };
});
beforeEach(async () => { fake.reset(); msFake.reset(); seedDemoData(); await reset(); await abortAllDurableObjects(); Object.assign(vars, demo); });
afterAll(() => { globalThis.fetch = originalFetch; for (const [key, value] of Object.entries(saved)) if (value === undefined) delete vars[key]; else vars[key] = value; });

describe("local demo", () => {
  it("runs every health check against both fake providers", async () => {
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(200);
    const lines: string[] = [];
    const failures = await health(send, "http://127.0.0.1:8791", (line) => lines.push(line));
    expect(failures, lines.join("\n")).toBe(0);
    expect(lines).toHaveLength(13);
    expect(lines.every((line) => line.startsWith("PASS "))).toBe(true);
  });

  it("rejects non-local requests and non-fake client IDs", async () => {
    expect((await send("https://example.com/__demo/setup", { method: "POST" })).status).toBe(403);
    vars.GOOGLE_CLIENT_ID = "real-client";
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(403);
    vars.GOOGLE_CLIENT_ID = demo.GOOGLE_CLIENT_ID;
    vars.MICROSOFT_CLIENT_ID = "real-client";
    expect((await send("http://127.0.0.1:8791/__demo/setup", { method: "POST" })).status).toBe(403);
  });

  it("does not bypass sign-in when demo mode is off", async () => {
    vars.DEMO_MODE = "";
    expect((await send("http://127.0.0.1:8791/api/state")).status).toBe(401);
  });

  it("reports failures and continues remaining checks", async () => {
    const lines: string[] = [];
    expect(await health(async () => new Response("down", { status: 503 }), "http://127.0.0.1:8791", (line) => lines.push(line))).toBe(13);
    expect(lines).toHaveLength(13);
    expect(lines.every((line) => line.startsWith("FAIL "))).toBe(true);
  });
});
