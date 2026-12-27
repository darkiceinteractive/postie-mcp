// Gmail API access. TokenCache keeps one access token per account (Google or Microsoft, so graph.ts uses it too).
// GmailClient has one method per Gmail endpoint that tools.ts calls. It only sends requests; what to ask for is decided in tools.ts.
// Whether a tool may run at all is decided in hub.ts.

import type { Env } from "./env";
import { GoogleAuthError, refreshAccessToken, type TokenResponse } from "./google";
import { DEAD_GRANT, MicrosoftAuthError } from "./microsoft";
import { ToolError } from "./tool-common";

export const DEFAULT_GMAIL_BASE = "https://gmail.googleapis.com";

/** The provider refused the stored refresh token. The owner must link the account again; hub.ts reports the status reauth_needed. */
export class ReauthRequired extends Error {
  constructor() {
    super("The provider refused the stored refresh token; the account must be linked again");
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

/**
 * Caches one access token and refreshes it a minute before it expires. Works for Google by default;
 * Microsoft passes its own `issue` and `onRotate` (see opts).
 */
export class TokenCache {
  private cached: (AccessToken & { expires: number }) | null = null;
  private generation = 0;

  constructor(
    private env: Env,
    private refreshToken: () => Promise<string>,
    private opts: {
      // Defaults to Google's token endpoint.
      issue?: (refreshToken: string) => Promise<TokenResponse>;
      // Called when the provider hands back a new refresh token (Microsoft rotates them).
      onRotate?: (refreshToken: string) => Promise<void>;
    } = {},
  ) {}

  // Concurrent callers share one in-flight refresh so parallel requests cost one token call.
  private pending: { gen: number; promise: Promise<AccessToken> } | null = null;

  // `rejected` is the token a caller just saw refused. It forces a refresh, but never one that
  // started at or before the refresh that issued that token, as it could return the same token.
  async get(rejected?: AccessToken): Promise<AccessToken> {
    // A token within a minute of expiry counts as expired.
    if (!rejected && this.cached && this.cached.expires - 60_000 > Date.now()) return this.cached;
    if (this.pending && (!rejected || this.pending.gen > rejected.gen)) return this.pending.promise;
    const gen = ++this.generation;
    const promise = this.refresh(gen).finally(() => {
      if (this.pending?.gen === gen) this.pending = null;
    });
    this.pending = { gen, promise };
    return promise;
  }

  private async refresh(gen: number): Promise<AccessToken> {
    try {
      const current = await this.refreshToken();
      const res = await (this.opts.issue ?? ((rt: string) => refreshAccessToken(this.env, rt)))(current);
      if (res.refresh_token && res.refresh_token !== current && this.opts.onRotate) await this.opts.onRotate(res.refresh_token);
      const issued = { token: res.access_token, scope: res.scope ?? "", gen, expires: Date.now() + res.expires_in * 1000 };
      // A slower, older refresh never overwrites a newer token.
      if (!this.cached || this.cached.gen < gen) this.cached = issued;
      return issued;
    } catch (e) {
      // A failed refresh drops any older token still cached, so it is not reused.
      if (this.cached && this.cached.gen < gen) this.cached = null;
      // A revoked or expired grant becomes ReauthRequired. Other errors pass through unchanged.
      if (e instanceof GoogleAuthError && e.code === "invalid_grant") throw new ReauthRequired();
      if (e instanceof MicrosoftAuthError && DEAD_GRANT.has(e.code)) throw new ReauthRequired();
      throw e;
    }
  }
}

const SEND_UNCONFIRMED = "The mail may have been sent. Check Sent before trying again.";

type Query = Record<string, string | number | string[] | undefined>;

/** Gmail requests for one account. See request() for the retry rule. */
export class GmailClient {
  private used = false;

  constructor(
    private env: Env,
    private tokens: TokenCache,
    // Budgeted fan-out turns this off: a retry would add an uncounted token call and a second request.
    private retryOn401 = true,
  ) {}

  private base() {
    return (this.env.GMAIL_API_BASE || DEFAULT_GMAIL_BASE).replace(/\/$/, "");
  }

  // `path` is relative to users/me. An array query value repeats its key. Errors throw GmailError.
  // `unconfirmed` replaces the message of any failure that leaves open whether Gmail carried the request out.
  async request<T = any>(method: string, path: string, opts: { query?: Query; body?: unknown; unconfirmed?: string } = {}): Promise<T> {
    const url = new URL(`${this.base()}/gmail/v1/users/me/${path}`);
    for (const [k, v] of Object.entries(opts.query ?? {})) {
      if (v === undefined) continue;
      for (const item of Array.isArray(v) ? v : [v]) url.searchParams.append(k, String(item));
    }
    // Only the first call of a client may retry, so a tool's follow-up calls (one per thread in
    // `search`) cannot each trigger a retry and a refresh.
    const mayRetry = this.retryOn401 && !this.used;
    this.used = true;
    const lost = (error: unknown): never => {
      throw opts.unconfirmed ? new ToolError(opts.unconfirmed) : error;
    };
    let rejected: AccessToken | undefined;
    for (let attempt = 0; ; attempt++) {
      const access = await this.tokens.get(rejected);
      const { token } = access;
      rejected = access;
      const res = await fetch(url, {
        method,
        headers: {
          authorization: `Bearer ${token}`,
          ...(opts.body !== undefined ? { "content-type": "application/json" } : {}),
        },
        body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined,
      }).catch(lost);
      if (res.status === 401 && attempt === 0 && mayRetry) {
        await res.body?.cancel().catch(() => {});
        continue;
      }
      if (!res.ok) {
        const data = (await res.json().catch(() => null)) as { error?: { message?: string } } | null;
        throw new GmailError(res.status, (res.status >= 500 && opts.unconfirmed) || (data?.error?.message ?? `Gmail API ${res.status}`));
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
  getSearchThread(id: string) {
    return this.request("GET", `threads/${encodeURIComponent(id)}`, {
      query: {
        format: "metadata",
        metadataHeaders: ["Subject", "From", "Date"],
        fields: "messages(id,labelIds,snippet,payload(headers(name,value)))",
      },
    });
  }
  getThread(id: string, format: "full" | "metadata" = "full") {
    return this.request("GET", `threads/${encodeURIComponent(id)}`, { query: { format } });
  }
  getMessage(id: string, format: "full" | "metadata" = "full") {
    return this.request("GET", `messages/${encodeURIComponent(id)}`, { query: { format } });
  }
  getAttachment(messageId: string, attachmentId: string) {
    return this.request("GET", `messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`);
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
