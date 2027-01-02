import { providerFetch, validTransferUrl } from "./provider-fetch";
// Thin Microsoft Graph client for the Outlook tools. request() handles the token, one refresh on 401, one wait on throttling, and errors.
// It is the counterpart of GmailClient in gmail.ts and shares that file's TokenCache.
// What to ask Graph for is decided in outlook-tools.ts.

import type { Env } from "./env";
import type { AccessToken, Tokens } from "./gmail";
import { graphBase } from "./microsoft";
import { boundedBytes } from "./slides-bytes";
import { ToolError } from "./tool-common";
import { readCapped } from "./events";

/** `status` is Graph's HTTP status. The tools check it, for example for a 404. */
export class GraphError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

type Query = Record<string, string | number | undefined>;

/** Graph folder ids for the well-known folders the tools use. A folder the mailbox lacks stays an empty string. */
export interface Folders {
  inbox: string;
  archive: string;
  junkemail: string;
  deleteditems: string;
  sentitems: string;
  drafts: string;
}

/** The well-known folder names Graph accepts in place of an id. */
export const FOLDER_NAMES = ["inbox", "archive", "junkemail", "deleteditems", "sentitems", "drafts"] as const;

/** Graph requests for one account. See request() for the retry rules. */
export class GraphClient {
  private used = false;

  get demoMode() { return this.env.DEMO_MODE === "1"; }

  async graphFetch(path: string): Promise<Response> {
    const token = await this.tokens.get();
    return providerFetch(this.env, `${graphBase(this.env)}/v1.0/me/${path}`, { redirect: "manual", headers: { authorization: `Bearer ${token.token}` } });
  }

  async sheetsFetch(path: string, init: RequestInit = {}): Promise<Response> {
    const access = await this.tokens.get();
    const headers = new Headers(init.headers);
    headers.set("authorization", `Bearer ${access.token}`);
    return providerFetch(this.env, `${graphBase(this.env)}/v1.0/me/${path}`, { ...init, headers, redirect: "manual" });
  }

  /** A request to an address that Graph gave for one upload or download. It carries no token. */
  transfer(url: URL, init: RequestInit = {}): Promise<Response> {
    return providerFetch(this.env, url, { ...init, redirect: "manual" });
  }

  constructor(
    private env: Env,
    private tokens: Tokens,
    // Folder ids never change, so the Hub keeps them per account across calls.
    private folderCache: { value?: Folders },
    private retryOn401 = true,
  ) {}

  async downloadMetadata(path: string, budget: number): Promise<{ name?: string; file?: { mimeType?: string } }> {
    if (budget < 1) throw new ToolError("Request budget exceeded");
    const token = await this.tokens.get();
    const res = await providerFetch(this.env, `${graphBase(this.env)}/v1.0/me/${path}?$select=name,file`, { headers: { authorization: `Bearer ${token.token}` }, redirect: "manual" });
    if (!res.ok) { await res.body?.cancel(); throw new GraphError(res.status, "Metadata request failed"); }
    const data = await readCapped(res.body, 1_000_000);
    if (data.over) throw new ToolError("File metadata is too large to process safely");
    try { return JSON.parse(data.text); } catch { throw new ToolError("Microsoft returned invalid file metadata"); }
  }

  async download(path: string, budget: number): Promise<{ bytes: number; base64: string; truncated?: boolean; note?: string }> {
    if (budget < 1) throw new ToolError("Request budget exceeded");
    const token = await this.tokens.get();
    const res = await providerFetch(this.env, `${graphBase(this.env)}/v1.0/me/${path}`, { headers: { authorization: `Bearer ${token.token}` }, redirect: "manual" });
    if (res.status >= 300 && res.status < 400) {
      const location = res.headers.get("location");
      await res.body?.cancel();
      let url: URL;
      try { url = new URL(location ?? ""); } catch { throw new ToolError("Microsoft returned an invalid download URL"); }
      if (!validTransferUrl(this.demoMode, url, "download")) throw new ToolError("Microsoft returned an invalid download URL");
      if (budget < 2) throw new ToolError("Request budget exceeded");
      const content = await this.transfer(url);
      if (!content.ok) { await content.body?.cancel(); throw new GraphError(content.status, "Download failed"); }
      return boundedBytes(content);
    }
    if (!res.ok) {
      await res.body?.cancel();
      throw new GraphError(res.status, "Download failed");
    }
    return boundedBytes(res);
  }

  // `textBody` asks for plain text bodies. `binary` returns the raw bytes and content type.
  // `location` does not follow a redirect and returns its Location as `{ location }`, so the token is never sent to the redirect's host.
  // `path` is relative to /me unless it starts with "/" (then relative to /v1.0); "" is /me itself.
  async request<T = any>(method: string, path: string, opts: { query?: Query; body?: unknown; textBody?: boolean; binary?: boolean; location?: boolean; maxJsonBytes?: number; retryOnThrottle?: boolean; retryOn503?: boolean; noRetry?: boolean } = {}): Promise<T> {
    const url = new URL(`${graphBase(this.env)}/v1.0${path.startsWith("/") ? path : path ? `/me/${path}` : "/me"}`);
    for (const [k, v] of Object.entries(opts.query ?? {})) if (v !== undefined) url.searchParams.set(k, String(v));
    // As in GmailClient: only a client's first call may retry, so follow-up calls cannot each add a refresh.
    const mayRetry = this.retryOn401 && !this.used;
    this.used = true;
    let rejected: AccessToken | undefined;
    let throttled = false;
    let refreshed = false;
    for (;;) {
      const access = await this.tokens.get(rejected);
      rejected = access;
      // Immutable ids survive a move between folders, so an id from get_thread still works after archive or trash.
      const prefer = ['IdType="ImmutableId"', ...(opts.textBody ? ['outlook.body-content-type="text"'] : [])];
      const headers: Record<string, string> = { authorization: `Bearer ${access.token}`, prefer: prefer.join(", ") };
      if (opts.body !== undefined) headers["content-type"] = "application/json";
      const res = await providerFetch(this.env, url, { method, headers, body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined, ...(opts.location || opts.noRetry ? { redirect: "manual" as const } : {}) });
      if (!opts.noRetry && res.status === 401 && !refreshed && mayRetry) {
        refreshed = true;
        await res.body?.cancel().catch(() => {});
        continue;
      }
      // Graph throttles bursts on one mailbox; wait as told, once, then give up. A throttled (429) request was not
      // carried out, so any method may repeat; a 503 might have been, so a POST (send, create, move) is not repeated.
      if (this.retryOn401 && !opts.noRetry && (res.status === 429 || (res.status === 503 && method !== "POST" && opts.retryOn503 !== false)) && !throttled && opts.retryOnThrottle !== false) {
        throttled = true;
        const wait = Math.min(Number(res.headers.get("retry-after")) || 1, 5);
        await res.body?.cancel();
        await new Promise((r) => setTimeout(r, wait * 1000));
        rejected = undefined;
        continue;
      }
      if (opts.location && (res.ok || (res.status >= 300 && res.status < 400))) {
        await res.body?.cancel();
        return { location: res.headers.get("location") ?? "" } as T;
      }
      if (res.status === 202 || res.status === 204) {
        await res.body?.cancel();
        return {} as T;
      }
      if (opts.maxJsonBytes !== undefined) {
        const data = await readCapped(res.body, opts.maxJsonBytes);
        if (data.over) throw new GraphError(413, "Microsoft response exceeds the byte limit.");
        if (!res.ok) throw new GraphError(res.status, `Microsoft Graph ${res.status}`);
        try { return JSON.parse(data.text) as T; } catch { throw new GraphError(502, "Microsoft returned an invalid response."); }
      }
      if (!res.ok) {
        if (opts.noRetry) { await res.body?.cancel(); throw new GraphError(res.status, `Microsoft Graph ${res.status}`); }
        const data = (await res.json().catch(() => null)) as { error?: { message?: string } } | null;
        throw new GraphError(res.status, data?.error?.message ?? `Microsoft Graph ${res.status}`);
      }
      if (opts.binary) return { type: res.headers.get("content-type") ?? "", bytes: await res.arrayBuffer() } as T;
      if (opts.noRetry) {
        const data = await readCapped(res.body, 1_000_000);
        if (data.over) throw new ToolError("Microsoft Teams response too large");
        try { return JSON.parse(data.text) as T; } catch { throw new ToolError("Microsoft Teams returned an invalid response"); }
      }
      return await res.json() as T;
    }
  }

  // One $batch call looks up every well-known folder id, so it costs one subrequest the first time and none after.
  async folders(opts: { retryOnThrottle?: boolean } = {}): Promise<Folders> {
    if (this.folderCache.value) return this.folderCache.value;
    const res = await this.request<{ responses?: { id: string; status: number; body?: { id?: string } }[] }>("POST", "/$batch", {
      retryOnThrottle: opts.retryOnThrottle,
      body: { requests: FOLDER_NAMES.map((name) => ({ id: name, method: "GET", url: `/me/mailFolders/${name}?$select=id` })) },
    });
    const out: Partial<Folders> = {};
    for (const r of res.responses ?? []) {
      if (r.status === 200 && typeof r.body?.id === "string" && (FOLDER_NAMES as readonly string[]).includes(r.id)) out[r.id as keyof Folders] = r.body.id;
    }
    // A mailbox without an Archive folder (some older ones) still works; archive then falls back to the well-known name.
    const value: Folders = { inbox: "", archive: "", junkemail: "", deleteditems: "", sentitems: "", drafts: "", ...out };
    // Only a whole answer is cached, so a lookup that failed is tried again on the next call. Archive is the one folder a mailbox may lack.
    const noArchive = res.responses?.some((r) => r.id === "archive" && r.status === 404);
    if (FOLDER_NAMES.every((name) => value[name] || (name === "archive" && noArchive))) this.folderCache.value = value;
    return value;
  }
}
