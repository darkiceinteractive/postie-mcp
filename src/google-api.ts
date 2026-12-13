import { providerFetch } from "./provider-fetch";
// Authorised requests to Google APIs other than Gmail, including Calendar and People.
// GoogleApiClient is the counterpart of GmailClient in gmail.ts and shares its TokenCache, so one account has one access token
// whichever API a tool calls. What to ask for is decided by the caller. Whether a tool may run is decided in hub.ts.

import type { Env } from "./env";
import { type AccessToken, type TokenCache } from "./gmail";

export const DEFAULT_GOOGLE_API_BASE = "https://www.googleapis.com";

/** `status` is Google's HTTP status; `reason` is the first error reason Google gave, such as notFound, insufficientPermissions or failedPrecondition. */
export class GoogleApiError extends Error {
  constructor(
    readonly status: number,
    message: string,
    readonly reason?: string,
  ) {
    super(message);
  }
}

interface GoogleErrorBody {
  error?: {
    message?: string;
    status?: string;
    errors?: { reason?: string }[];
    details?: { reason?: string }[];
  };
}

/**
 * Base URL for one request. `host` is a fixed constant from the calling module (for example the People API host), never request input.
 * A GOOGLE_API_BASE override (tests) replaces every host; a trailing slash is removed.
 */
export const googleApiBase = (env: Env, host: string = DEFAULT_GOOGLE_API_BASE) =>
  ((env as Env & { GOOGLE_API_BASE?: string }).GOOGLE_API_BASE || host).replace(/\/$/, "");

type Query = Record<string, string | number | string[] | undefined>;

/** Requests to Google's REST APIs for one account. See request() for the retry rule. */
export class GoogleApiClient {
  private used = false;

  constructor(
    private env: Env,
    private tokens: TokenCache,
    // As in GmailClient: budgeted fan-out turns this off, because a retry would add an uncounted token call.
    private retryOn401 = true,
  ) {}

  // `path` starts with "/" and is relative to the API host, for example /v1/people:searchContacts.
  // The caller percent-encodes every id it puts into the path. An array query value repeats its key. Errors throw GoogleApiError.
  async request<T = any>(method: string, path: string, opts: { query?: Query; body?: unknown; host?: string } = {}): Promise<T> {
    const url = new URL(`${googleApiBase(this.env, opts.host)}${path}`);
    for (const [k, v] of Object.entries(opts.query ?? {})) {
      if (v === undefined) continue;
      for (const item of Array.isArray(v) ? v : [v]) url.searchParams.append(k, String(item));
    }
    // Only the first call of a client may retry, so a tool's follow-up calls cannot each trigger a retry and a refresh.
    const mayRetry = this.retryOn401 && !this.used;
    this.used = true;
    let rejected: AccessToken | undefined;
    for (let attempt = 0; ; attempt++) {
      const access = await this.tokens.get(rejected);
      rejected = access;
      const res = await providerFetch(this.env, url, {
        method,
        headers: {
          authorization: `Bearer ${access.token}`,
          ...(opts.body !== undefined ? { "content-type": "application/json" } : {}),
        },
        body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined,
      });
      if (res.status === 401 && attempt === 0 && mayRetry) {
        await res.body?.cancel();
        continue;
      }
      if (!res.ok) {
        const data = (await res.json().catch(() => null)) as GoogleErrorBody | null;
        const reason = data?.error?.errors?.[0]?.reason ?? data?.error?.details?.find((d) => d.reason)?.reason ?? data?.error?.status;
        throw new GoogleApiError(res.status, data?.error?.message ?? `Google API ${res.status}`, reason);
      }
      return (res.status === 204 ? {} : await res.json()) as T;
    }
  }
}
