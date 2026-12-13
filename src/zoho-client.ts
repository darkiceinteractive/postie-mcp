import { providerFetch } from "./provider-fetch";
// Thin Zoho client for the Zoho tools. request() handles the token, one refresh on a refused token, one wait on throttling,
// the `{ status, data }` envelope and errors. It is the counterpart of GraphClient in graph.ts and shares gmail.ts's TokenCache.
// Each service uses a fixed host for the account's data centre.

import type { Env } from "./env";
import { type AccessToken, TokenCache } from "./gmail";
import { type ZohoDc, type ZohoFolders, type ZohoMeta, zohoDc, zohoMailBase } from "./zoho";

/** `status` is Zoho's HTTP status. The tools check it, for example for a 404. */
export class ZohoError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

export type ZohoService = "mail" | "calendar" | "contacts" | "workdrive";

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
  retryOnThrottle?: boolean;
}

export const SEND_UNCONFIRMED = "The mail may have been sent. Check Sent before trying again. The draft has been kept.";

export interface ZohoBinary {
  type: string;
  bytes: ArrayBuffer;
}

// Zoho allows 30 API calls a minute and its throttle answer is not documented; a 429, or a refusal that says the limit
// was reached, is taken as one.
const THROTTLE_TEXT = /\b(?:rate[ -]?limit(?:ed|ing)?|requests?\s+(?:rate\s+)?limit|too many\s+(?:requests|api calls)|throttl(?:e|ed|ing))\b/i;
const NON_REQUEST_LIMIT = /\b(?:attachment|file|message|size|storage|recipient|quota)\b/i;
const THROTTLE_MESSAGE = "Zoho's limit of 30 requests a minute was reached. Try again in a minute.";

const SERVICE_HOSTS: Record<Exclude<ZohoService, "mail">, Partial<Record<ZohoDc, string>>> = {
  calendar: { us: "calendar.zoho.com", au: "calendar.zoho.com.au" },
  contacts: { us: "contacts.zoho.com", au: "contacts.zoho.com.au" },
  workdrive: {
    us: "www.zohoapis.com", eu: "www.zohoapis.eu", in: "www.zohoapis.in", au: "www.zohoapis.com.au",
    jp: "www.zohoapis.jp", ca: "www.zohoapis.ca", sa: "www.zohoapis.sa", ae: "www.zohoapis.ae",
  },
};

export const zohoServiceAvailable = (dc: ZohoDc, service: ZohoService): boolean => service === "mail" || !!SERVICE_HOSTS[service][dc];

export const availableInRegion = (service: ZohoService) => (account: { sub: string; provider: string }) => {
  if (account.provider !== "zoho") return true;
  const dc = zohoDc(account.sub.split(":")[1]);
  return !!dc && zohoServiceAvailable(dc, service);
};

const serviceBase = (env: Env, service: ZohoService, dc: ZohoDc): string => {
  switch (service) {
    case "mail":
      return `${zohoMailBase(env, dc)}/api`;
    case "calendar":
    case "contacts":
    case "workdrive":
      if (!zohoServiceAvailable(dc, service)) throw new ZohoError(0, `Zoho ${service} is not available in this data centre`);
      return `https://${SERVICE_HOSTS[service][dc]}${service === "workdrive" ? "/workdrive" : ""}/api/v1`;
  }
};

type Envelope = { status?: { code?: number; description?: string }; data?: unknown; errorCode?: unknown; errors?: unknown; error?: unknown };
const SERVICE_LABEL = { mail: "Zoho Mail", contacts: "Zoho Contacts", calendar: "Zoho Calendar", workdrive: "Zoho WorkDrive" };
const ACCEPT = { mail: "application/json", calendar: "application/json+large", contacts: "application/json", workdrive: "application/vnd.api+json" };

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
    private subject?: string,
  ) {}

  get zuid(): string {
    const parts = /^zoho:([a-z]+):(\d+)$/.exec(this.subject ?? "");
    if (!parts || parts[1] !== this.dc) throw new ZohoError(0, "Link this Zoho account again to use WorkDrive.");
    return parts[2];
  }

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
    let throttled = !this.retryOn401 || !!opts.once || opts.retryOnThrottle === false;
    let refreshed = false;
    for (;;) {
      const access = await this.tokens.get(rejected);
      rejected = access;
      const headers: Record<string, string> = { authorization: `Zoho-oauthtoken ${access.token}`, accept: ACCEPT[service] };
      let body: BodyInit | undefined;
      if (opts.raw !== undefined) {
        headers["content-type"] = "application/octet-stream";
        body = opts.raw;
      } else if (opts.body !== undefined) {
        headers["content-type"] = "application/json";
        body = JSON.stringify(opts.body);
      }
      let res: Response;
      let text: string;
      try {
        res = await providerFetch(this.env, url, { method, headers, body });
        if (res.ok && opts.binary) return { type: res.headers.get("content-type") ?? "", bytes: await res.arrayBuffer() } as T;
        text = await res.text();
      } catch (error) {
        if (opts.once) throw new ZohoError(0, SEND_UNCONFIRMED);
        throw error;
      }
      let json: Envelope | null = null;
      try {
        json = text ? (JSON.parse(text) as Envelope) : null;
      } catch {
        json = null;
      }
      const tokenRejected = res.status === 401 || json?.errorCode === "INVALID_OAUTHTOKEN" ||
        (json?.data as { errorCode?: unknown } | undefined)?.errorCode === "INVALID_OAUTHTOKEN";
      if (tokenRejected && !refreshed && mayRetry) {
        refreshed = true;
        continue;
      }
      const status = tokenRejected ? 401 : res.status;
      const detail = service === "mail" ? errorText(status, json) : `${SERVICE_LABEL[service]} ${status}`;
      if (opts.once && res.status >= 500) throw new ZohoError(res.status, `${detail}. ${SEND_UNCONFIRMED}`);
      const limited = res.status === 429 || ((res.status === 400 || res.status === 500) && THROTTLE_TEXT.test(detail) && !NON_REQUEST_LIMIT.test(detail));
      if (limited) {
        if (throttled) throw new ZohoError(res.status, res.status === 429 ? THROTTLE_MESSAGE : detail);
        throttled = true;
        const after = res.headers.get("retry-after");
        const wait = after !== null && after.trim() !== "" && Number.isFinite(Number(after)) ? Math.min(Math.max(Number(after), 0), 5) : 2;
        await new Promise((r) => setTimeout(r, wait * 1000));
        if (!refreshed) rejected = undefined;
        continue;
      }
      // A refused token can also come back with HTTP 200 and an error code in the envelope.
      if (!res.ok || tokenRejected) throw new ZohoError(status, detail);
      if (service !== "mail") {
        const errors = json?.errors;
        if (!json || typeof json !== "object" || Array.isArray(json) || json.error || json.errorCode ||
            (errors !== undefined && (!Array.isArray(errors) || errors.length > 0)) || (json.status?.code ?? 0) >= 400) {
          throw new ZohoError(res.status, `${SERVICE_LABEL[service]} returned an invalid or error response`);
        }
        return json as T;
      }
      // Actions such as updatemessage answer with a status and no data.
      return (json?.data ?? {}) as T;
    }
  }
}
