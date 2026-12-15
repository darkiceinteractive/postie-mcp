import { afterEach, describe, expect, it, vi } from "vitest";
import { budgetedEnv, providerFetch, PROVIDER_TIMEOUT_MS, PROVIDER_MAX_BYTES } from "../src/provider-fetch";

import type { Env } from "../src/env";
import { refreshAccessToken } from "../src/google";

const live = { DEMO_MODE: "" };

afterEach(() => { vi.unstubAllGlobals(); vi.useRealTimers(); });

describe("provider fetch", () => {
  it("requests gzip for reads, uses Google's gzip user agent and preserves headers", async () => {
    const fake = vi.fn(async (_url: string | URL, _init: RequestInit) => new Response("ok"));
    vi.stubGlobal("fetch", fake);
    await (await providerFetch(live, "https://gmail.googleapis.com/gmail/v1/users/me/profile", { headers: { authorization: "Bearer fake", accept: "application/json" } })).text();
    const headers = new Headers(fake.mock.calls[0][1]?.headers);
    expect(headers.get("accept-encoding")).toBe("gzip");
    expect(headers.get("user-agent")).toContain("gzip");
    expect(headers.get("authorization")).toBe("Bearer fake");
    expect(headers.get("accept")).toBe("application/json");
  });

  it("respects compression and user-agent overrides, ranges and write headers", async () => {
    const fake = vi.fn(async (_url: string | URL, _init: RequestInit) => new Response("ok"));
    vi.stubGlobal("fetch", fake);
    await (await providerFetch(live, "https://www.googleapis.com/file", { headers: { "accept-encoding": "identity", "user-agent": "custom" } })).text();
    await (await providerFetch(live, "https://graph.microsoft.com/file", { headers: { range: "bytes=0-9" } })).text();
    await (await providerFetch(live, "https://graph.microsoft.com/file", { method: "POST", headers: { "content-type": "application/json" }, body: "{}" })).text();
    const first = new Headers(fake.mock.calls[0][1]?.headers);
    expect(first.get("accept-encoding")).toBe("identity");
    expect(first.get("user-agent")).toBe("custom");
    expect(new Headers(fake.mock.calls[1][1]?.headers).has("accept-encoding")).toBe(false);
    expect(new Headers(fake.mock.calls[2][1]?.headers).has("accept-encoding")).toBe(false);
    expect(fake.mock.calls[2][1]?.body).toBe("{}");
  });

  it("keeps manual redirect status and metadata and forces manual redirects in demo", async () => {
    const fake = vi.fn(async (_url: string | URL, _init: RequestInit) => new Response(null, { status: 302, headers: { location: "https://example.test/target" } }));
    vi.stubGlobal("fetch", fake);
    const response = await providerFetch({ DEMO_MODE: "1" }, "http://127.0.0.1:8792/graph/file", { redirect: "follow" });
    expect(response.status).toBe(302);
    expect(response.headers.get("location")).toBe("https://example.test/target");
    expect(fake.mock.calls[0][1]?.redirect).toBe("manual");
    expect(() => providerFetch({ DEMO_MODE: "1" }, "https://example.test/file")).toThrow(/local fake server/);
  });

  it("rejects an incomplete Google token instead of authorizing a provider request", async () => {
    for (const body of [{}, null, { access_token: " ", expires_in: 3600 }, { access_token: "test", expires_in: 0 }]) {
      vi.stubGlobal("fetch", vi.fn(async () => Response.json(body)));
      await expect(refreshAccessToken(live as Env, "fake")).rejects.toMatchObject({ code: "token_error" });
    }
  });

  it("propagates a deadline after Google token headers arrived", async () => {
    vi.useFakeTimers();
    const cancel = vi.fn();
    vi.stubGlobal("fetch", vi.fn(async () => new Response(new ReadableStream<Uint8Array>({ pull: () => new Promise(() => {}), cancel }))));
    const rejected = expect(refreshAccessToken(live as Env, "fake")).rejects.toMatchObject({ name: "TimeoutError" });
    await vi.advanceTimersByTimeAsync(PROVIDER_TIMEOUT_MS);
    await rejected;
    expect(cancel).toHaveBeenCalledTimes(1);
  });

  it("aborts a stalled fetch once without retrying", async () => {
    vi.useFakeTimers();
    const fake = vi.fn((_url: string | URL, _init: RequestInit) => new Promise<Response>(() => {}));
    vi.stubGlobal("fetch", fake);
    const result = providerFetch(live, "https://graph.microsoft.com/file", { method: "POST", body: "payload" });
    const rejected = expect(result).rejects.toMatchObject({ name: "TimeoutError" });
    await vi.advanceTimersByTimeAsync(PROVIDER_TIMEOUT_MS);
    await rejected;
    expect(fake).toHaveBeenCalledTimes(1);
    expect(fake.mock.calls[0][1]?.signal?.aborted).toBe(true);
  });

  it("shares a read allowance across accounts without carrying it to the next operation", async () => {
    const fake = vi.fn(async () => new Response("12345"));
    vi.stubGlobal("fetch", fake);
    const bytes = { remaining: 9 };
    const first = budgetedEnv(live, bytes);
    const second = budgetedEnv(live, bytes);
    expect(await (await providerFetch(first, "https://graph.test/messages")).text()).toBe("12345");
    await expect((await providerFetch(second, "https://gmail.test/mail")).text()).rejects.toThrow("Shared response limit");
    await expect(providerFetch(first, "https://graph.test/more")).rejects.toThrow("Shared response limit");
    expect(fake).toHaveBeenCalledTimes(2);
    expect(await (await providerFetch(live, "https://graph.test/messages")).text()).toBe("12345");
  });

  it("counts decoded chunks and cancels an oversized response despite a small declared length", async () => {
    const chunk = new Uint8Array(1024 * 1024);
    const cancel = vi.fn();
    vi.stubGlobal("fetch", vi.fn(async () => new Response(new ReadableStream({
      pull(controller) { controller.enqueue(chunk); }, cancel,
    }), { headers: { "content-length": "512" } })));
    const response = await providerFetch(live, "https://graph.microsoft.com/messages");
    const reader = response.body!.getReader();
    for (let i = 0; i < PROVIDER_MAX_BYTES / chunk.length; i++) expect((await reader.read()).done).toBe(false);
    await expect(reader.read()).rejects.toThrow("16 MiB");
    expect(cancel).toHaveBeenCalledTimes(1);
  });

  it("times out and cancels a stalled response body", async () => {
    vi.useFakeTimers();
    const cancel = vi.fn();
    vi.stubGlobal("fetch", vi.fn(async () => new Response(new ReadableStream<Uint8Array>({ pull: () => new Promise(() => {}), cancel }))));
    const response = await providerFetch(live, "https://graph.microsoft.com/file");
    const text = response.text();
    const rejected = expect(text).rejects.toMatchObject({ name: "TimeoutError" });
    await vi.advanceTimersByTimeAsync(PROVIDER_TIMEOUT_MS);
    await rejected;
    expect(cancel).toHaveBeenCalledTimes(1);
  });

  it("preserves a caller's earlier abort while reading and propagates cancellation", async () => {
    const cancel = vi.fn();
    vi.stubGlobal("fetch", vi.fn(async () => new Response(new ReadableStream<Uint8Array>({ pull: () => new Promise(() => {}), cancel }))));
    const controller = new AbortController();
    const response = await providerFetch(live, "https://graph.microsoft.com/file", { signal: controller.signal });
    const text = response.text();
    const rejected = expect(text).rejects.toMatchObject({ name: "AbortError" });
    controller.abort(new DOMException("Cancelled", "AbortError"));
    await rejected;
    expect(cancel).toHaveBeenCalledTimes(1);
  });

  it("cancels the upstream stream when a consumer stops reading", async () => {
    const cancel = vi.fn();
    vi.stubGlobal("fetch", vi.fn(async () => new Response(new ReadableStream<Uint8Array>({ cancel }))));
    const response = await providerFetch(live, "https://graph.microsoft.com/file");
    await response.body!.cancel("done");
    expect(cancel).toHaveBeenCalledTimes(1);
  });
});
