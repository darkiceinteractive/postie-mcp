// Authorised requests to Google APIs other than Gmail (Calendar now, Drive later). GoogleApiClient is the counterpart of GmailClient
// in gmail.ts and shares its TokenCache, so one account has one access token whichever API a tool calls.
// What to ask for is decided by the caller (google-calendar.ts). Whether a tool may run at all is decided in hub.ts.

import type { Env } from "./env";
import { type AccessToken, type TokenCache } from "./gmail";

export const DEFAULT_GOOGLE_API_BASE = "https://www.googleapis.com";

/** `status` is Google's HTTP status; `reason` is the first error reason Google gave, such as notFound or insufficientPermissions. */
export class GoogleApiError extends Error {
  constructor(
    readonly status: number,
    message: string,
    readonly reason?: string,
  ) {
    super(message);
  }
}

// GOOGLE_API_BASE is the test override. It is read through this type so the client works before env.ts declares it.
type EnvWithApiBase = Env & { GOOGLE_API_BASE?: string };

/** Base URL of Google's REST APIs. The env override is for tests; a trailing slash is removed. */
export const googleApiBase = (env: EnvWithApiBase) => (env.GOOGLE_API_BASE || DEFAULT_GOOGLE_API_BASE).replace(/\/$/, "");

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

  // `path` starts with "/" and is relative to the API host, for example /calendar/v3/users/me/calendarList.
  // The caller percent-encodes every id it puts into the path. An array query value repeats its key. Errors throw GoogleApiError.
  async request<T = any>(method: string, path: string, opts: { query?: Query; body?: unknown } = {}): Promise<T> {
    const url = new URL(`${googleApiBase(this.env)}${path}`);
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
      const res = await fetch(url, {
        method,
        headers: {
          authorization: `Bearer ${access.token}`,
          ...(opts.body !== undefined ? { "content-type": "application/json" } : {}),
        },
        body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined,
      });
      if (res.status === 401 && attempt === 0 && mayRetry) continue;
      if (!res.ok) {
        const data = (await res.json().catch(() => null)) as { error?: { message?: string; errors?: { reason?: string }[] } } | null;
        throw new GoogleApiError(res.status, data?.error?.message ?? `Google API ${res.status}`, data?.error?.errors?.[0]?.reason);
      }
      return (res.status === 204 ? {} : await res.json()) as T;
    }
  }
}
