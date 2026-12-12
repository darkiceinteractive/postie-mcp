// Thin Zoho client for the Zoho tools. request() handles the token, one refresh on a refused token, one wait on throttling,
// the `{ status, data }` envelope and errors. It is the counterpart of GraphClient in graph.ts and shares gmail.ts's TokenCache.
// What to ask Zoho for is decided in zoho-tools.ts. Calendar and WorkDrive add their own `service` later.

import type { Env } from "./env";
import { type AccessToken, TokenCache } from "./gmail";
import { type ZohoDc, type ZohoFolders, type ZohoMeta, zohoMailBase } from "./zoho";

/** `status` is Zoho's HTTP status. The tools check it, for example for a 404. */
export class ZohoError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

export type ZohoService = "mail";

type Query = Record<string, string | number | boolean | undefined>;

export interface ZohoRequestOptions {
  query?: Query;
  // Sent as JSON.
  body?: unknown;
  // Sent as application/octet-stream, for an attachment upload.
  raw?: Uint8Array;
  // Returns `{ type, bytes }` instead of unwrapping JSON, for an attachment download.
  binary?: boolean;
  // Never repeated, not even after a refused token or a throttle answer: for a send, where a repeat could send twice.
  once?: boolean;
}

export interface ZohoBinary {
  type: string;
  bytes: ArrayBuffer;
}

// Zoho allows 30 API calls a minute and its throttle answer is not documented; a 429, or a refusal that says the limit
// was reached, is taken as one.
const THROTTLE_TEXT = /limit|too many|throttl/i;
const THROTTLE_MESSAGE = "Zoho's limit of 30 requests a minute was reached. Try again in a minute.";

const serviceBase = (env: Env, service: ZohoService, dc: ZohoDc): string => {
  switch (service) {
    case "mail":
      return `${zohoMailBase(env, dc)}/api`;
  }
};

type Envelope = { status?: { code?: number; description?: string }; data?: unknown };

/** Text for an error answer: Zoho's description, plus its moreInfo or errorCode when given. Never the request. */
function errorText(status: number, json: Envelope | null): string {
  const data = (json?.data ?? {}) as { moreInfo?: unknown; errorCode?: unknown };
  const detail = [data.moreInfo, data.errorCode].find((x) => typeof x === "string" && x) as string | undefined;
  const description = typeof json?.status?.description === "string" ? json.status.description : "";
  const text = [description, detail].filter(Boolean).join(": ");
  return text ? `Zoho Mail ${status}: ${text}` : `Zoho Mail ${status}`;
}

/** Zoho requests for one account. See request() for the retry rules. */
export class ZohoClient {
  private used = false;

  constructor(
    private env: Env,
    private tokens: TokenCache,
    private meta: ZohoMeta,
    private retryOn401 = true,
  ) {}

  get dc(): ZohoDc {
    return this.meta.dc;
  }

  get accountId(): string {
    return this.meta.accountId;
  }

  get folders(): ZohoFolders {
    return this.meta.folders;
  }

  /**
   * One call to a Zoho service. For mail, `path` is relative to /api/accounts/<accountId> unless it starts with "/"
   * (then relative to /api). Ids in `path` must already be validated and encoded by the caller.
   */
  async request<T = any>(service: ZohoService, method: string, path: string, opts: ZohoRequestOptions = {}): Promise<T> {
    const rel = path.startsWith("/") ? path : `/accounts/${encodeURIComponent(this.meta.accountId)}${path ? `/${path}` : ""}`;
    const url = new URL(`${serviceBase(this.env, service, this.meta.dc)}${rel}`);
    for (const [k, v] of Object.entries(opts.query ?? {})) if (v !== undefined) url.searchParams.set(k, String(v));
    // As in GmailClient: only a client's first call may retry, so follow-up calls cannot each add a refresh.
    const mayRetry = this.retryOn401 && !this.used && !opts.once;
    this.used = true;
    let rejected: AccessToken | undefined;
    let throttled = !!opts.once;
    let refreshed = false;
    for (;;) {
      const access = await this.tokens.get(rejected);
      rejected = access;
      const headers: Record<string, string> = { authorization: `Zoho-oauthtoken ${access.token}`, accept: "application/json" };
      let body: BodyInit | undefined;
      if (opts.raw !== undefined) {
        headers["content-type"] = "application/octet-stream";
        body = opts.raw;
      } else if (opts.body !== undefined) {
        headers["content-type"] = "application/json";
        body = JSON.stringify(opts.body);
      }
      const res = await fetch(url, { method, headers, body });
      if (res.ok && opts.binary) return { type: res.headers.get("content-type") ?? "", bytes: await res.arrayBuffer() } as T;
      const text = await res.text();
      let json: Envelope | null = null;
      try {
        json = text ? (JSON.parse(text) as Envelope) : null;
      } catch {
        json = null;
      }
      const errorCode = (json?.data as { errorCode?: unknown } | undefined)?.errorCode;
      if ((res.status === 401 || errorCode === "INVALID_OAUTHTOKEN") && !refreshed && mayRetry) {
        refreshed = true;
        continue;
      }
      const limited = res.status === 429 || ((res.status === 400 || res.status === 500) && THROTTLE_TEXT.test(errorText(res.status, json)));
      if (limited) {
        // Only a 429 is surely the limit; otherwise keep Zoho's own text, and after a send that may have gone through, say so.
        if (throttled) throw res.status === 429 ? new ZohoError(429, THROTTLE_MESSAGE) : new ZohoError(res.status, `${errorText(res.status, json)}${opts.once && res.status === 500 ? ". The mail may have been sent: check Sent before trying again." : ""}`);
        throttled = true;
        const after = res.headers.get("retry-after");
        const wait = after !== null && after.trim() !== "" && Number.isFinite(Number(after)) ? Math.min(Math.max(Number(after), 0), 5) : 2;
        await new Promise((r) => setTimeout(r, wait * 1000));
        if (!refreshed) rejected = undefined;
        continue;
      }
      // A refused token can also come back with HTTP 200 and an error code in the envelope.
      if (!res.ok || errorCode === "INVALID_OAUTHTOKEN") {
        const status = res.ok ? 401 : res.status;
        throw new ZohoError(status, errorText(status, json));
      }
      // Actions such as updatemessage answer with a status and no data.
      return (json?.data ?? {}) as T;
    }
  }
}
