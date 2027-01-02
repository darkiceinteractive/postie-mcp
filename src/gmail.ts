import { providerFetch, ProviderResponseTooLarge } from "./provider-fetch";
import { fakeOrigin } from "./demo-origins";
import { parseThreadBatch, threadBatch } from "./gmail-batch";
import { MAX_ATTACHMENT_BYTES, ToolError } from "./tool-common";
import { readCapped } from "./events";
// Gmail API access. TokenCache keeps one access token per account (Google, Microsoft or Zoho, so graph.ts and zoho-client.ts use it too).
// GmailClient has one method per Gmail endpoint that tools.ts calls. It only sends requests; what to ask for is decided in tools.ts.
// Whether a tool may run at all is decided in hub.ts.

import type { Env } from "./env";
import { GoogleAuthError, refreshAccessToken, type TokenResponse } from "./google";
import { DEAD_GRANT, MicrosoftAuthError } from "./microsoft";
import { ZOHO_DEAD_GRANT, ZohoAuthError } from "./zoho";

export const DEFAULT_GMAIL_BASE = "https://gmail.googleapis.com";
const SEARCH_BATCH_SIZE = 5;
const SEND_UNCONFIRMED = "The mail may have been sent. Check Sent before trying again.";
// An attachment at the limit, as base64 inside its JSON reply.
const MAX_ATTACHMENT_REPLY_BYTES = Math.ceil(MAX_ATTACHMENT_BYTES * 1.4);

type SizedPart = { body?: { attachmentId?: string; size?: number }; parts?: SizedPart[] };
const attachmentParts = (p: SizedPart | undefined): { attachmentId?: string; size?: number }[] =>
  p ? [...(p.body?.attachmentId ? [p.body] : []), ...(p.parts ?? []).flatMap(attachmentParts)] : [];

/** Number of search summaries per request for the configured endpoint. */
export function gmailSearchBatchSize(env: Env): number {
  const base = (env.GMAIL_API_BASE || DEFAULT_GMAIL_BASE).replace(/\/$/, "");
  return base === DEFAULT_GMAIL_BASE || (env.DEMO_MODE === "1" && base === fakeOrigin + "/gmail") ? SEARCH_BATCH_SIZE : 1;
}

/** The provider refused the stored refresh token. The owner must link the account again; hub.ts reports the status reauth_needed. */
export class ReauthRequired extends Error {
  constructor() {
    super("The provider refused the stored refresh token; the account must be linked again");
  }
}

export const UNREADABLE_TEXT = "The saved sign-in cannot be read with the current TOKEN_KEY (unreadable). Restore the previous key, or add the account again on the accounts page.";

/** The stored refresh token does not open with the current TOKEN_KEY. The provider has not refused anything, so nothing is stored about it. */
export class UnreadableToken extends ToolError {
  constructor() {
    super(UNREADABLE_TEXT);
  }
}

/** `status` is Gmail's HTTP status. hub.ts shows it to the client with the message. */
export class GmailError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

export interface AccessToken {
  token: string;
  scope: string;
  // Number of the refresh that issued this token.
  gen: number;
}

// How long a token that replaced a refused one is kept although it is refused too. Another would fare no better, and Zoho issues only 10 in 10 minutes.
const KEEP_REFUSED_MS = 2 * 60_000;

/**
 * Caches one access token and refreshes it a minute before it expires. Works for Google by default;
 * Microsoft passes its own `issue` and `onRotate` (see opts).
 */
export class TokenCache {
  private cached: (AccessToken & { expires: number }) | null = null;
  private generation = 0;
  // When a refused token was last given up for a new one.
  private replacedAt = -Infinity;

  constructor(
    private env: Env,
    private refreshToken: () => Promise<string>,
    private opts: {
      // Defaults to Google's token endpoint.
      issue?: (refreshToken: string, env: Env) => Promise<TokenResponse>;
      // Called when the provider hands back a new refresh token (Microsoft rotates them).
      onRotate?: (refreshToken: string) => Promise<void>;
      // Called when a provider refuses the cached access token, for a copy kept elsewhere.
      onReject?: () => void;
      // Called when the provider refuses the refresh token, before ReauthRequired is thrown.
      onDead?: () => void;
    } = {},
  ) {}

  // Concurrent callers share one in-flight refresh so parallel requests cost one token call.
  private pending: { gen: number; promise: Promise<AccessToken> } | null = null;

  // `rejected` is the token a caller just saw refused. It forces a refresh, but never one that
  // started at or before the refresh that issued that token, as it could return the same token.
  // A token cached since then is newer than the refused one, so it is used as it is.
  // `env` is the caller's, so that a request for a new token is counted for the call that caused it.
  async get(rejected?: AccessToken, env = this.env): Promise<AccessToken> {
    // A token within a minute of expiry counts as expired.
    if (this.cached && this.cached.expires - 60_000 > Date.now() && (!rejected || this.cached.gen > rejected.gen || this.justReplaced())) return this.cached;
    if (this.pending && (!rejected || this.pending.gen > rejected.gen)) return this.pending.promise;
    const gen = ++this.generation;
    const promise = this.refresh(gen, env).finally(() => {
      if (this.pending?.gen === gen) this.pending = null;
    });
    this.pending = { gen, promise };
    return promise;
  }

  private justReplaced(): boolean {
    return Date.now() - this.replacedAt < KEEP_REFUSED_MS;
  }

  /** Drops the cached token if it is the one a provider just refused, so the next get() asks for a new one. One that has just replaced a refused token is kept. Costs no request. */
  reject(token: string): void {
    if (this.cached?.token !== token || this.justReplaced()) return;
    this.replacedAt = Date.now();
    this.cached = null;
    this.opts.onReject?.();
  }

  private async refresh(gen: number, env: Env): Promise<AccessToken> {
    try {
      const current = await this.refreshToken();
      const res = await (this.opts.issue ?? ((rt: string) => refreshAccessToken(env, rt)))(current, env);
      if (res.refresh_token && res.refresh_token !== current && this.opts.onRotate) await this.opts.onRotate(res.refresh_token);
      const issued = { token: res.access_token, scope: res.scope ?? "", gen, expires: Date.now() + res.expires_in * 1000 };
      // A slower, older refresh never overwrites a newer token.
      if (!this.cached || this.cached.gen < gen) this.cached = issued;
      return issued;
    } catch (e) {
      // A failed refresh drops any older token still cached, so it is not reused.
      if (this.cached && this.cached.gen < gen) this.cached = null;
      // A revoked or expired grant becomes ReauthRequired. Other errors pass through unchanged.
      if ((e instanceof GoogleAuthError && e.code === "invalid_grant") ||
          (e instanceof MicrosoftAuthError && DEAD_GRANT.has(e.code)) ||
          (e instanceof ZohoAuthError && ZOHO_DEAD_GRANT.has(e.code))) {
        this.opts.onDead?.();
        throw new ReauthRequired();
      }
      throw e;
    }
  }
}

/** What the API clients use of a TokenCache. */
export type Tokens = Pick<TokenCache, "get" | "reject">;

type Query = Record<string, string | number | string[] | undefined>;

/** Gmail requests for one account. See request() for the retry rule. */
export class GmailClient {
  private used = false;

  async googleApiFetch(service: "docs" | "drive", path: string, init: RequestInit = {}): Promise<Response> {
    const base = (this.env.GOOGLE_API_BASE || (service === "docs" ? "https://docs.googleapis.com" : "https://www.googleapis.com")).replace(/\/$/, "");
    const token = await this.tokens.get();
    return providerFetch(this.env, `${base}${path}`, { ...init, redirect: "manual", headers: { ...Object.fromEntries(new Headers(init.headers)), authorization: `Bearer ${token.token}` } });
  }

  async sheetsFetch(service: "sheets" | "drive", path: string, init: RequestInit = {}): Promise<Response> {
    const base = (this.env.GOOGLE_API_BASE || (service === "sheets" ? "https://sheets.googleapis.com" : "https://www.googleapis.com")).replace(/\/$/, "");
    const access = await this.tokens.get();
    const headers = new Headers(init.headers);
    headers.set("authorization", `Bearer ${access.token}`);
    return providerFetch(this.env, `${base}${path}`, { ...init, headers, redirect: "manual" });
  }

  constructor(
    private env: Env,
    private tokens: Tokens,
    // Budgeted fan-out turns this off: a retry would add an uncounted token call and a second request.
    private retryOn401 = true,
  ) {}

  private base() {
    return (this.env.GMAIL_API_BASE || DEFAULT_GMAIL_BASE).replace(/\/$/, "");
  }

  driveFetch(url: URL, init: RequestInit) {
    return providerFetch(this.env, url, init);
  }

  googleApiBase(fallback: string): string {
    return (this.env.GOOGLE_API_BASE || fallback).replace(/\/$/, "");
  }

  // `path` is relative to users/me. An array query value repeats its key. Errors throw GmailError.
  // `unconfirmed` replaces the message of any failure that leaves open whether Gmail carried the request out.
  async request<T = any>(method: string, path: string, opts: { query?: Query; body?: unknown; maxJsonBytes?: number; unconfirmed?: string } = {}): Promise<T> {
    const url = new URL(`${this.base()}/gmail/v1/users/me/${path}`);
    for (const [k, v] of Object.entries(opts.query ?? {})) {
      if (v === undefined) continue;
      for (const item of Array.isArray(v) ? v : [v]) url.searchParams.append(k, String(item));
    }
    // Only the first call of a client may retry, so a tool's follow-up calls (one per thread in
    // `search`) cannot each trigger a retry and a refresh.
    const mayRetry = this.retryOn401 && !this.used;
    this.used = true;
    let rejected: AccessToken | undefined;
    let refreshed = false;
    let throttled = false;
    const lost = (error: unknown): never => {
      throw opts.unconfirmed ? new ToolError(opts.unconfirmed) : error;
    };
    for (;;) {
      const access = await this.tokens.get(rejected);
      const { token } = access;
      rejected = access;
      const res = await providerFetch(this.env, url, {
        method,
        headers: {
          authorization: `Bearer ${token}`,
          "accept-encoding": "gzip",
          "user-agent": "Postie (gzip)",
          ...(opts.body !== undefined ? { "content-type": "application/json" } : {}),
        },
        body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined,
      }).catch(lost);
      if (res.status === 401 && !refreshed && mayRetry) {
        refreshed = true;
        await res.body?.cancel().catch(() => {});
        continue;
      }
      // A 429 was not carried out, so any method may repeat, and it says nothing against the token.
      if (res.status === 429 && !throttled && this.retryOn401) {
        throttled = true;
        rejected = undefined;
        await res.body?.cancel().catch(() => {});
        await new Promise((r) => setTimeout(r, Math.min(Number(res.headers.get("retry-after")) || 1, 5) * 1000));
        continue;
      }
      if (!res.ok) {
        const data = (await res.json().catch(() => null)) as { error?: { message?: string } } | null;
        throw new GmailError(res.status, (res.status >= 500 && opts.unconfirmed) || (data?.error?.message ?? `Gmail API ${res.status}`));
      }
      if (opts.maxJsonBytes !== undefined) {
        const data = await readCapped(res.body, opts.maxJsonBytes);
        if (data.over) throw new ToolError(`Attachment is over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
        return JSON.parse(data.text) as T;
      }
      return (res.status === 204 ? {} : await res.json().catch(lost)) as T;
    }
  }

  // Spam and Trash are left out of Gmail results unless includeSpamTrash is set.
  searchThreads(q: string, maxResults: number, includeSpamTrash = false) {
    return this.request<{ threads?: { id: string }[]; nextPageToken?: string }>("GET", "threads", {
      query: { q, maxResults, includeSpamTrash: includeSpamTrash ? "true" : undefined },
    });
  }
  getThread(id: string, format: "full" | "metadata" = "full", searchSummary = false) {
    return this.request("GET", `threads/${encodeURIComponent(id)}`, { query: { format, ...(searchSummary ? { metadataHeaders: ["Subject", "From", "Date"], fields: "messages(id,labelIds,snippet,payload(headers(name,value)))" } : {}) } });
  }
  // Null stands for a thread deleted since it was listed, so one does not fail the whole search.
  private searchThread(id: string) {
    return this.getThread(id, "metadata", true).catch((error) => {
      if (error instanceof GmailError && error.status === 404) return null;
      throw error;
    });
  }
  async getSearchThreads(ids: string[], callBudget = 0): Promise<any[]> {
    if (ids.length > 25 || ids.some(id => typeof id !== "string" || !/^[A-Za-z0-9_-]{1,512}$/.test(id))) throw new ToolError("Gmail returned an invalid thread list.");
    if (ids.length < 2) return Promise.all(ids.map(id => this.searchThread(id)));
    const base = this.base();
    const batchSize = gmailSearchBatchSize(this.env);
    if (batchSize === 1) {
      return Promise.all(ids.map((id) => this.searchThread(id)));
    }
    const results: any[] = [];
    // One list request plus one per chunk. Only a named search may spend extra calls on individual reads.
    let spare = this.retryOn401 ? callBudget - 1 - Math.ceil(ids.length / batchSize) : 0;
    for (let i = 0; i < ids.length; i += batchSize) {
      const chunk = ids.slice(i, i + batchSize);
      if (chunk.length === 1) results.push(await this.searchThread(chunk[0]));
      else {
        try {
          results.push(...await this.getSearchThreadBatch(base, chunk));
        } catch (error) {
          if (!(error instanceof ProviderResponseTooLarge)) throw error;
          if (spare < chunk.length) throw new ToolError("Gmail batch response exceeds the 16 MiB limit. Try a smaller max_results, or search one thread at a time.");
          spare -= chunk.length;
          for (const id of chunk) results.push(await this.searchThread(id));
        }
      }
    }
    return results;
  }

  private async getSearchThreadBatch(base: string, ids: string[]): Promise<any[]> {
    const { boundary, body } = threadBatch(ids);
    const access = await this.tokens.get();
    this.used = true;
    const res = await providerFetch(this.env, `${base}/batch/gmail/v1`, {
      method: "POST",
      headers: { authorization: `Bearer ${access.token}`, "content-type": `multipart/mixed; boundary=${boundary}`, "accept-encoding": "gzip", "user-agent": "Postie (gzip)" },
      body,
    });
    let response: string;
    try { response = new TextDecoder().decode(await res.arrayBuffer()); }
    catch (error) {
      if (!res.ok && error instanceof ProviderResponseTooLarge) throw new GmailError(res.status, `Gmail API ${res.status}`);
      throw error;
    }
    if (!res.ok) {
      let data: { error?: { message?: string } } | null = null;
      try { data = JSON.parse(response); } catch { /* Provider errors are not always JSON. */ }
      throw new GmailError(res.status, data?.error?.message ?? `Gmail API ${res.status}`);
    }
    return parseThreadBatch(res.headers.get("content-type"), response, ids.length).map(({ status, data }) => {
      if (status === 404) return null;
      if (status < 200 || status >= 300) throw new GmailError(status, data?.error?.message ?? `Gmail API ${status}`);
      if (!Array.isArray(data?.messages)) throw new ToolError("Gmail returned an invalid thread summary.");
      return data;
    });
  }
  getMessage(id: string, format: "full" | "metadata" = "full") {
    return this.request("GET", `messages/${encodeURIComponent(id)}`, { query: { format } });
  }
  // The size is read from the message first, so a large attachment is refused before its bytes are downloaded.
  async getAttachment(messageId: string, attachmentId: string) {
    const message = (await this.getMessage(messageId)) as { payload?: SizedPart };
    const parts = attachmentParts(message.payload);
    // Gmail may issue a new attachment id on each read. An unlisted id is refused only if every attachment is too large.
    const named = parts.find((p) => p.attachmentId === attachmentId);
    const size = named ? (named.size ?? 0) : parts.length ? Math.min(...parts.map((p) => p.size ?? 0)) : 0;
    if (size > MAX_ATTACHMENT_BYTES) throw new ToolError(`Attachment is ${size} bytes, over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
    return this.request("GET", `messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`, { maxJsonBytes: MAX_ATTACHMENT_REPLY_BYTES });
  }
  listLabels() {
    return this.request<{ labels?: { id: string; name: string; type?: string }[] }>("GET", "labels");
  }
  createLabel(name: string) {
    return this.request("POST", "labels", { body: { name, labelListVisibility: "labelShow", messageListVisibility: "show" } });
  }
  // Gmail changes a thread by adding and removing label ids: archive removes INBOX, read removes UNREAD, star adds STARRED.
  modifyThread(id: string, addLabelIds: string[], removeLabelIds: string[]) {
    return this.request("POST", `threads/${encodeURIComponent(id)}/modify`, { body: { addLabelIds, removeLabelIds } });
  }
  trashThread(id: string) {
    return this.request("POST", `threads/${encodeURIComponent(id)}/trash`);
  }
  untrashThread(id: string) {
    return this.request("POST", `threads/${encodeURIComponent(id)}/untrash`);
  }
  getDraft(id: string, format: "full" | "metadata" = "full") {
    return this.request("GET", `drafts/${encodeURIComponent(id)}`, { query: { format } });
  }
  createDraft(raw: string, threadId?: string) {
    return this.request("POST", "drafts", { body: { message: { raw, ...(threadId ? { threadId } : {}) } } });
  }
  updateDraft(id: string, raw: string, threadId?: string) {
    return this.request("PUT", `drafts/${encodeURIComponent(id)}`, { body: { message: { raw, ...(threadId ? { threadId } : {}) } } });
  }
  deleteDraft(id: string) {
    return this.request("DELETE", `drafts/${encodeURIComponent(id)}`);
  }
  // The only call in this file that sends mail. tools.ts puts it in the send group, which is off by default.
  sendDraft(id: string) {
    return this.request("POST", "drafts/send", { body: { id }, unconfirmed: SEND_UNCONFIRMED });
  }
  listFilters() {
    return this.request("GET", "settings/filters");
  }
  createFilter(filter: unknown) {
    return this.request("POST", "settings/filters", { body: filter });
  }
  listSendAs() {
    return this.request("GET", "settings/sendAs");
  }
}
