import { abortAllDurableObjects, reset } from "cloudflare:test";
import { HttpResponse, http } from "msw";
import { beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { deliver, parseSecret } from "../src/events";
import { registrableDomain } from "../src/setup";
import { fake, installFake, OWNER, useHandlers } from "./fake-google";
import { seed, stub } from "./helpers";
import { b64u, go, Jar, ORIGIN, send, uiLogin } from "./mcp-client";

useHandlers(http.get("https://avatar.test/*", () => new HttpResponse(new Uint8Array([1, 2, 3]), { headers: { "content-type": "image/png" } })));
beforeAll(installFake);
beforeEach(async () => { fake.reset(); await reset(); await abortAllDurableObjects(); });

async function begin() {
  const response = await send("/oauth/register", {
    method: "POST", headers: { "content-type": "application/json" },
    body: JSON.stringify({ client_name: "Local review", redirect_uris: ["https://client.test/cb"], token_endpoint_auth_method: "none" }),
  });
  const client = await response.json() as { client_id: string };
  const challenge = b64u(await crypto.subtle.digest("SHA-256", new TextEncoder().encode("x".repeat(64))));
  const query = new URLSearchParams({ client_id: client.client_id, response_type: "code", state: "check",
    code_challenge: challenge, code_challenge_method: "S256", scope: "mcp", resource: ORIGIN + "/mcp", redirect_uri: "https://client.test/cb" });
  const jar = new Jar();
  const page = await go(jar, "/authorize?" + query);
  const handle = /name="handle" value="([^"]+)"/.exec(await page.text())?.[1];
  if (!handle) throw Error("Missing consent form");
  const answer = (decision: string) => go(jar, "/authorize", { method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ handle, decision }) });
  return { jar, answer };
}

function denied(response: Response) {
  const url = new URL(response.headers.get("location")!);
  expect(url.origin + url.pathname).toBe("https://client.test/cb");
  expect(url.searchParams.get("state")).toBe("check");
  expect(url.searchParams.get("error")).toBe("access_denied");
  expect(url.searchParams.has("code")).toBe(false);
}

describe("owner, consent and session boundaries", () => {
  it.each(["deny", ""])("rejects a consent decision of %j without starting provider login", async decision => {
    const { answer, jar } = await begin();
    denied(await answer(decision));
    expect((await go(jar, "/api/state")).status).toBe(401);
    expect(fake.calls).toEqual([]);
  });

  it("does not issue a grant after consent if the upstream login is cancelled", async () => {
    const { answer, jar } = await begin();
    const login = new URL((await answer("approve")).headers.get("location")!);
    const params = new URLSearchParams({ error: "access_denied", state: login.searchParams.get("state")! });
    denied(await go(jar, "/login/callback?" + params));
    expect((await go(jar, "/api/state")).status).toBe(401);
  });

  it("rejects an incomplete authorization request without redirecting", async () => {
    const res = await send("/authorize");
    expect(res.status).toBe(400);
    expect(res.headers.has("location")).toBe(false);
    expect(await res.text()).toContain("Cannot continue");
  });

  it("rejects a consent submission without its browser handle", async () => {
    const res = await send("/authorize", { method: "POST", body: new URLSearchParams({ decision: "approve" }) });
    expect(res.status).toBe(400);
    expect(res.headers.has("location")).toBe(false);
  });

  it("never treats a cancelled UI login or a stale callback as an owner session", async () => {
    const jar = new Jar();
    const login = new URL((await go(jar, "/login")).headers.get("location")!);
    const params = new URLSearchParams({ error: "access_denied", state: login.searchParams.get("state")! });
    const response = await go(jar, "/login/callback?" + params);
    expect(response.status).toBe(400);
    expect(await response.text()).toContain("Sign-in cancelled");
    expect((await go(jar, "/login/callback?error=access_denied")).status).toBe(400);
    expect((await go(jar, "/api/state")).status).toBe(401);
  });

  it("requires same origin for logout, then clears the owner session", async () => {
    const { jar } = await uiLogin(OWNER);
    expect((await go(jar, "/logout", { method: "POST", headers: { origin: "https://foreign.test" } })).status).toBe(403);
    expect((await go(jar, "/api/state")).status).toBe(200);
    const response = await go(jar, "/logout", { method: "POST", headers: { origin: ORIGIN } });
    expect(response.headers.get("location")).toBe("/");
    expect((await go(jar, "/api/state")).status).toBe(401);
  });

  it("keeps account photos private and distinguishes cached photos from absent ones", async () => {
    const a = await seed("first@example.test");
    const b = await seed("second@example.test");
    await stub().upsertAccount({ sub: a.sub, email: a.email, scopes: a.scopes, photoUrl: "https://avatar.test/first=s64" });
    const path = (sub: string) => "/api/accounts/" + encodeURIComponent(sub) + "/photo";
    expect((await send(path(a.sub))).status).toBe(401);
    const { jar } = await uiLogin(OWNER);
    const first = await go(jar, path(a.sub));
    expect(first.headers.get("cache-control")).toContain("private");
    expect(first.headers.get("content-type")).toBe("image/png");
    expect([...new Uint8Array(await first.arrayBuffer())]).toEqual([1, 2, 3]);
    const second = await go(jar, path(b.sub));
    expect(second.status).toBe(204);
    expect(second.headers.get("cache-control")).toContain("private");
  });

  it("rejects a change to a missing account without changing the default or enabled actions", async () => {
    await seed("first@example.test");
    const before = await stub().accountState();
    const { jar } = await uiLogin(OWNER);
    const r = await go(jar, "/api/accounts/missing/default", { method: "POST", headers: { origin: ORIGIN, "content-type": "application/json" }, body: "{}" });
    expect(r.status).toBe(400);
    expect(await r.json()).toEqual({ error: "No such account" });
    expect(await stub().accountState()).toEqual(before);
  });

  it.each([["PUT", "/authorize", 405], ["POST", "/missing", 404], ["GET", "/api/accounts/unknown/switch", 404]] as const)(
    "refuses unsupported %s %s", async (method, path, status) => {
      const { jar } = await uiLogin(OWNER);
      expect((await go(jar, path, { method, headers: { origin: ORIGIN } })).status).toBe(status);
    });

  it.each([["postie.tenant.workers.dev", "tenant.workers.dev"], ["account.example.com.au", "example.com.au"],
    ["account.example.co.uk", "example.co.uk"], ["a.b.example.test", "example.test"], ["localhost", "localhost"],
    ["127.0.0.1", "127.0.0.1"], ["[::1]", "[::1]"]])("derives the setup domain for %s", (host, expected) => {
      expect(registrableDomain("https://" + host)).toBe(expected);
    });
});

describe("webhook transport failures", () => {
  it.each([
    [new DOMException("cancelled", "AbortError"), "timeout"],
    [new DOMException("slow", "TimeoutError"), "timeout"],
    [new Error("certificate failure"), "tls_error"],
    [new Error("no route"), "connection_refused"],
  ] as const)("returns a bounded failure category for %s", async (cause, error) => {
    const fetch = vi.spyOn(globalThis, "fetch").mockRejectedValueOnce(cause);
    try {
      const result = await deliver("https://receiver.test/check", crypto.getRandomValues(new Uint8Array(32)), "sub", "id", "{}");
      expect(result).toEqual({ ok: false, error });
      expect(fetch).toHaveBeenCalledTimes(1);
    } finally { fetch.mockRestore(); }
  });

  it("rejects an invalid signing secret without contacting the receiver", () => {
    expect(() => parseSecret("whsec_!")).toThrow(/whsec_/);
    expect(fake.calls).toEqual([]);
  });
});
