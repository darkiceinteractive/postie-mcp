// The logic of the install-link Worker: tag parsing, the page cached from GitHub, and the counting. index.ts supplies the real fetch, clock and bundled copy.
// Privacy rule: the only things recorded are the 5 values in Hit. Never store an IP address, the user agent or anything that ties two fetches together.
/** The part of an Analytics Engine binding this Worker uses. */
export interface Dataset {
  writeDataPoint(point: { blobs?: string[]; doubles?: number[]; indexes?: string[] }): void;
}

/**
 * Bindings and variables. Everything is optional: with no SOURCE_URL only the bundled page is served, and counting is off without FETCHES.
 * Google Analytics forwarding runs only when both GA values are set.
 */
export interface Env {
  FETCHES?: Dataset;
  SOURCE_URL?: string;
  GA_MEASUREMENT_ID?: string;
  GA_API_SECRET?: string;
}

/** The part of the Workers execution context this Worker uses. */
export interface Ctx {
  waitUntil(promise: Promise<unknown>): void;
}

/** Everything with side effects, passed in so tests can fake it. `bundled` is the copy of the page built into the Worker. */
export interface Deps {
  fetch: typeof fetch;
  now: () => number;
  bundled: string;
  newId: () => string;
}

/** What is recorded for one fetch. medium and campaign are empty strings when absent. */
export interface Hit {
  source: string;
  medium: string;
  campaign: string;
  family: string;
  country: string;
}

/** Sources counted by name. Any other tag is stored as `other`; add new ones here and redeploy. */
export const SOURCES = new Set([
  "linkedin", "readme", "medium", "github", "npm", "x", "reddit", "hn", "youtube", "newsletter", "docs", "site",
]);

// Shape kept for medium and campaign tags.
const TAG = /^[a-z0-9_-]{1,32}$/;
// How long a good copy from GitHub is reused.
const CACHE_MS = 5 * 60 * 1000;
// After a failed fetch, how long to leave GitHub alone.
const RETRY_MS = 60 * 1000;
const FETCH_TIMEOUT_MS = 3000;
// Largest page accepted from GitHub, measured in UTF-16 code units (string length), not bytes.
const MAX_BYTES = 100_000;

/** `src` or `utm_source`, as a name from SOURCES, `other` if unlisted, or `none` if there is no tag. */
export function sourceOf(params: URLSearchParams): string {
  const raw = params.get("src") || params.get("utm_source");
  if (!raw) return "none";
  return SOURCES.has(raw) ? raw : "other";
}

/** Medium and campaign are free-form tags, so only a short lowercase shape is kept. */
export function tagOf(raw: string | null): string {
  if (raw === null || raw === "") return "";
  return TAG.test(raw) ? raw : "other";
}

/** Fetch tools often send a browser-like agent with their own name inside, so the named clients are tested first. */
export function familyOf(userAgent: string | null): string {
  const ua = (userAgent ?? "").toLowerCase();
  if (!ua) return "other";
  if (ua.includes("claude") || ua.includes("anthropic")) return "claude";
  if (ua.includes("chatgpt") || ua.includes("openai") || ua.includes("codex") || ua.includes("gptbot")) return "chatgpt";
  if (ua.startsWith("curl/") || ua.startsWith("wget/")) return "curl";
  if (ua.includes("mozilla/")) return "browser";
  return "other";
}

/** The 2-letter country Cloudflare reports, or XX when it is missing or not in that shape. */
export function countryOf(request: Request): string {
  const country = (request as { cf?: { country?: unknown } }).cf?.country;
  return typeof country === "string" && /^[A-Z]{2}$/.test(country) ? country : "XX";
}

/** Reduces a request to the 5 recorded values. */
export function hitOf(request: Request): Hit {
  const params = new URL(request.url).searchParams;
  return {
    source: sourceOf(params),
    medium: tagOf(params.get("utm_medium")),
    campaign: tagOf(params.get("utm_campaign")),
    family: familyOf(request.headers.get("user-agent")),
    country: countryOf(request),
  };
}

// Held per Worker instance, so it lasts only as long as the instance does.
let cached: { text: string; at: number } | null = null;
let failedAt: number | null = null;

/** Clears the held copy and the retry timer. For tests. */
export function resetCache(): void {
  cached = null;
  failedAt = null;
}

// Accepts only text that starts with a top-level heading and is within MAX_BYTES.
function usable(text: string): boolean {
  return text.startsWith("# ") && text.length <= MAX_BYTES;
}

/**
 * The live page from GitHub, held for five minutes. A failed fetch serves the last good copy, then the bundled one,
 * and GitHub is left alone for a minute so readers are not kept waiting on a timeout.
 */
export async function loadPage(env: Env, deps: Deps): Promise<{ text: string; from: "github" | "cache" | "stale" | "bundled" }> {
  const now = deps.now();
  if (cached && now - cached.at < CACHE_MS) return { text: cached.text, from: "cache" };
  if (env.SOURCE_URL && (failedAt === null || now - failedAt >= RETRY_MS)) {
    failedAt = now;
    try {
      const res = await deps.fetch(env.SOURCE_URL, { signal: AbortSignal.timeout(FETCH_TIMEOUT_MS) });
      if (res.ok) {
        const text = await res.text();
        if (usable(text)) {
          cached = { text, at: now };
          failedAt = null;
          return { text, from: "github" };
        }
      }
    } catch {
      // Falls through to the copies below.
    }
  }
  if (cached) return { text: cached.text, from: "stale" };
  return { text: deps.bundled, from: "bundled" };
}

/** The Google Analytics Measurement Protocol body for one fetch. The location is left out when the country is XX. */
export function gaBody(hit: Hit, clientId: string): string {
  const campaign: Record<string, string> = { source: hit.source };
  if (hit.medium) campaign.medium = hit.medium;
  if (hit.campaign) campaign.campaign = hit.campaign;
  return JSON.stringify({
    client_id: clientId,
    user_location: hit.country === "XX" ? undefined : { country_id: hit.country },
    events: [
      { name: "campaign_details", params: campaign },
      {
        name: "install_fetch",
        params: {
          fetch_source: hit.source,
          fetch_medium: hit.medium || "(none)",
          fetch_campaign: hit.campaign || "(none)",
          client_family: hit.family,
          engagement_time_msec: 1,
        },
      },
    ],
  });
}

// Sends one fetch to GA4. Any failure is swallowed.
async function forwardToGa(env: Env, deps: Deps, hit: Hit): Promise<void> {
  const url = new URL("https://www.google-analytics.com/mp/collect");
  url.searchParams.set("measurement_id", env.GA_MEASUREMENT_ID!);
  url.searchParams.set("api_secret", env.GA_API_SECRET!);
  try {
    // A fresh random id per fetch: nothing ties two fetches together.
    await deps.fetch(url, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: gaBody(hit, deps.newId()),
      signal: AbortSignal.timeout(FETCH_TIMEOUT_MS),
    });
  } catch {
    // Counting must never break the page.
  }
}

/**
 * Serves /install.md for GET and HEAD and answers 404 or 405 otherwise. Only GET is counted.
 * A data point holds source, medium, campaign, client family and country, in that order.
 */
export async function handle(request: Request, env: Env, ctx: Ctx, deps: Deps): Promise<Response> {
  const url = new URL(request.url);
  if (url.pathname !== "/install.md") return new Response("Not found\n", { status: 404, headers: { "content-type": "text/plain; charset=utf-8" } });
  if (request.method !== "GET" && request.method !== "HEAD") {
    return new Response("Method not allowed\n", { status: 405, headers: { allow: "GET, HEAD", "content-type": "text/plain; charset=utf-8" } });
  }
  const page = await loadPage(env, deps);
  if (request.method === "GET") {
    const hit = hitOf(request);
    try {
      env.FETCHES?.writeDataPoint({
        blobs: [hit.source, hit.medium, hit.campaign, hit.family, hit.country],
        doubles: [1],
        indexes: [hit.source],
      });
    } catch {
      // Counting must never break the page.
    }
    if (env.GA_MEASUREMENT_ID && env.GA_API_SECRET) ctx.waitUntil(forwardToGa(env, deps, hit));
  }
  return new Response(request.method === "HEAD" ? null : page.text, {
    headers: {
      "content-type": "text/markdown; charset=utf-8",
      "cache-control": "no-store",
      "x-install-copy": page.from,
    },
  });
}
