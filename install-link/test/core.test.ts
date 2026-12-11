import { beforeEach, describe, expect, it } from "vitest";
import { familyOf, gaBody, handle, resetCache, sourceOf, tagOf, type Deps, type Env } from "../src/core";

const LIVE = "# Live page\n";
const BUNDLED = "# Bundled page\n";

function setup(overrides: { github?: () => Promise<Response>; env?: Partial<Env> } = {}) {
  const points: { blobs?: string[]; doubles?: number[]; indexes?: string[] }[] = [];
  const calls: { url: string; init?: RequestInit }[] = [];
  const waits: Promise<unknown>[] = [];
  let clock = 1_000_000;
  const env: Env = {
    FETCHES: { writeDataPoint: (p) => void points.push(p) },
    SOURCE_URL: "https://raw.test/AI-AUTO-SETUP.md",
    ...overrides.env,
  };
  const deps: Deps = {
    fetch: (async (input: RequestInfo | URL, init?: RequestInit) => {
      const url = String(input);
      calls.push({ url, init });
      if (url.startsWith("https://raw.test/")) return (overrides.github ?? (async () => new Response(LIVE)))();
      return new Response(null, { status: 204 });
    }) as typeof fetch,
    now: () => clock,
    bundled: BUNDLED,
    newId: () => "test-id",
  };
  const get = (path: string, headers: Record<string, string> = {}, method = "GET") =>
    handle(new Request("https://install.test" + path, { method, headers }), env, { waitUntil: (p) => void waits.push(p) }, deps);
  return { points, calls, waits, get, tick: (ms: number) => { clock += ms; } };
}

beforeEach(() => resetCache());

describe("labels", () => {
  it("keeps listed sources and folds the rest into other", () => {
    expect(sourceOf(new URLSearchParams("src=linkedin"))).toBe("linkedin");
    expect(sourceOf(new URLSearchParams("utm_source=medium"))).toBe("medium");
    expect(sourceOf(new URLSearchParams("src=readme&utm_source=linkedin"))).toBe("readme");
    expect(sourceOf(new URLSearchParams("src=LinkedIn"))).toBe("other");
    expect(sourceOf(new URLSearchParams("src=someone@example.test"))).toBe("other");
    expect(sourceOf(new URLSearchParams("src=&utm_source=linkedin"))).toBe("linkedin");
    expect(sourceOf(new URLSearchParams(""))).toBe("none");
  });

  it("keeps only short lowercase tags for medium and campaign", () => {
    expect(tagOf("social")).toBe("social");
    expect(tagOf("launch_2026-12")).toBe("launch_2026-12");
    expect(tagOf("Has Spaces")).toBe("other");
    expect(tagOf("a".repeat(33))).toBe("other");
    expect(tagOf(null)).toBe("");
  });

  it("reduces a user agent to a family", () => {
    expect(familyOf("Claude-User/1.0")).toBe("claude");
    expect(familyOf("Mozilla/5.0 AppleWebKit/537.36 (KHTML, like Gecko); compatible; ChatGPT-User/1.0")).toBe("chatgpt");
    expect(familyOf("codex-cli/1.2.3")).toBe("chatgpt");
    expect(familyOf("curl/8.7.1")).toBe("curl");
    expect(familyOf("Mozilla/5.0 (Macintosh) Safari/605.1.15")).toBe("browser");
    expect(familyOf("python-requests/2.32")).toBe("other");
    expect(familyOf(null)).toBe("other");
  });
});

describe("GET /install.md", () => {
  it("serves the live page as markdown and records one data point", async () => {
    const t = setup();
    const res = await t.get("/install.md?src=linkedin&utm_medium=social&utm_campaign=launch", { "user-agent": "curl/8.7.1" });
    expect(res.status).toBe(200);
    expect(res.headers.get("content-type")).toBe("text/markdown; charset=utf-8");
    expect(res.headers.get("set-cookie")).toBeNull();
    expect(await res.text()).toBe(LIVE);
    expect(t.points).toEqual([{ blobs: ["linkedin", "social", "launch", "curl", "XX"], doubles: [1], indexes: ["linkedin"] }]);
  });

  it("stores no address and no full user agent", async () => {
    const t = setup();
    const agent = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) Safari/605.1.15";
    await t.get("/install.md?src=readme", { "user-agent": agent, "cf-connecting-ip": "203.0.113.7", "x-forwarded-for": "203.0.113.7" });
    const stored = JSON.stringify(t.points);
    expect(stored).not.toContain("203.0.113.7");
    expect(stored).not.toContain("Macintosh");
    expect(t.points[0].blobs).toEqual(["readme", "", "", "browser", "XX"]);
  });

  it("holds the live page for five minutes, then fetches again", async () => {
    const t = setup();
    await t.get("/install.md");
    await t.get("/install.md");
    expect(t.calls.length).toBe(1);
    t.tick(5 * 60 * 1000 + 1);
    await t.get("/install.md");
    expect(t.calls.length).toBe(2);
    expect(t.points.length).toBe(3);
  });

  it("falls back to the bundled copy when GitHub fails", async () => {
    for (const github of [
      async () => new Response("gone", { status: 404 }),
      async () => new Response("<html>not the page</html>"),
      async () => { throw new Error("network down"); },
    ]) {
      resetCache();
      const t = setup({ github });
      const res = await t.get("/install.md");
      expect(res.status).toBe(200);
      expect(res.headers.get("x-install-copy")).toBe("bundled");
      expect(await res.text()).toBe(BUNDLED);
      expect(t.points.length).toBe(1);
    }
  });

  it("serves the last good copy when a later fetch fails", async () => {
    let fail = false;
    const t = setup({ github: async () => (fail ? new Response("no", { status: 500 }) : new Response(LIVE)) });
    await t.get("/install.md");
    fail = true;
    t.tick(5 * 60 * 1000 + 1);
    const res = await t.get("/install.md");
    expect(res.headers.get("x-install-copy")).toBe("stale");
    expect(await res.text()).toBe(LIVE);
  });

  it("leaves GitHub alone for a minute after a failed fetch", async () => {
    const t = setup({ github: async () => new Response("no", { status: 500 }) });
    await t.get("/install.md");
    await t.get("/install.md");
    expect(t.calls.length).toBe(1);
    t.tick(60 * 1000);
    await t.get("/install.md");
    expect(t.calls.length).toBe(2);
  });

  it("answers other paths and methods without counting them", async () => {
    const t = setup();
    expect((await t.get("/")).status).toBe(404);
    expect((await t.get("/install.md", {}, "POST")).status).toBe(405);
    const head = await t.get("/install.md", {}, "HEAD");
    expect(head.status).toBe(200);
    expect(await head.text()).toBe("");
    expect(t.points.length).toBe(0);
  });
});

describe("Google Analytics forward", () => {
  it("is off unless both secrets are set", async () => {
    const t = setup({ env: { GA_MEASUREMENT_ID: "G-TEST" } });
    await t.get("/install.md?src=linkedin");
    expect(t.waits.length).toBe(0);
    expect(t.calls.every((c) => !c.url.includes("google-analytics"))).toBe(true);
  });

  it("sends source, medium and family, and nothing that identifies the reader", async () => {
    const t = setup({ env: { GA_MEASUREMENT_ID: "G-TEST", GA_API_SECRET: "test-secret" } });
    await t.get("/install.md?src=linkedin&utm_medium=social", { "user-agent": "curl/8.7.1", "cf-connecting-ip": "203.0.113.7" });
    await Promise.all(t.waits);
    const call = t.calls.find((c) => c.url.startsWith("https://www.google-analytics.com/mp/collect?"));
    expect(call?.url).toContain("measurement_id=G-TEST");
    const body = JSON.parse(String(call?.init?.body));
    expect(body.client_id).toBe("test-id");
    expect(body.events[0]).toEqual({ name: "campaign_details", params: { source: "linkedin", medium: "social" } });
    expect(body.events[1].name).toBe("install_fetch");
    expect(body.events[1].params.client_family).toBe("curl");
    expect(String(call?.init?.body)).not.toContain("203.0.113.7");
    expect(String(call?.init?.body)).not.toContain("curl/8.7.1");
  });

  it("builds a country only when one is known", () => {
    const hit = { source: "readme", medium: "", campaign: "", family: "other", country: "AU" };
    expect(JSON.parse(gaBody(hit, "id")).user_location).toEqual({ country_id: "AU" });
    expect(JSON.parse(gaBody({ ...hit, country: "XX" }, "id")).user_location).toBeUndefined();
  });
});
