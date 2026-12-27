import { bytes as readBytes } from "./docs-transport";
import { providerFetch, turnedAway } from "./provider-fetch";
// Thin Zoho client for the Zoho tools. request() handles the token, one refresh on a refused token, one wait on throttling,
// the `{ status, data }` envelope and errors. It is the counterpart of GraphClient in graph.ts and shares gmail.ts's TokenCache.
// Each service uses a fixed host for the account's data centre.

import type { Env } from "./env";
import type { AccessToken, Tokens } from "./gmail";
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

export type ZohoService = "mail" | "calendar" | "calendar-v2" | "contacts" | "workdrive" | "workdrive-download" | "writer" | "sheet" | "show" | "cliq";

type Query = Record<string, string | number | boolean | undefined>;

export interface ZohoRequestOptions {
  query?: Query;
  form?: Record<string, string>;
  multipart?: FormData;
  // Sent as JSON.
  body?: unknown;
  // Sent as application/octet-stream, for an attachment upload.
  raw?: Uint8Array;
  // Returns `{ type, bytes }` instead of unwrapping JSON, for an attachment download.
  binary?: boolean;
  maxBytes?: number;
  // A write with an uncertain outcome must never be repeated automatically.
  once?: boolean;
  retryOnThrottle?: boolean;
}

/** Contacts answers 200 with a 404 in the body both for a missing record and for a list with nothing in it. */
export class ZohoNothingFound extends ZohoError {}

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

const apiHosts = {
  us: "www.zohoapis.com", eu: "www.zohoapis.eu", in: "www.zohoapis.in", au: "www.zohoapis.com.au",
  jp: "www.zohoapis.jp", ca: "www.zohoapis.ca", sa: "www.zohoapis.sa", ae: "www.zohoapis.ae",
};
const regionalHosts = (app: "sheet" | "show" | "cliq") => ({
  us: `${app}.zoho.com`, eu: `${app}.zoho.eu`, in: `${app}.zoho.in`, au: `${app}.zoho.com.au`,
  jp: `${app}.zoho.jp`, ca: `${app}.zohocloud.ca`, sa: `${app}.zoho.sa`,
});
type App = Exclude<ZohoService, "mail">;
const SERVICE_HOSTS: Record<App, Partial<Record<ZohoDc, string>>> = {
  calendar: { us: "calendar.zoho.com", au: "calendar.zoho.com.au" },
  "calendar-v2": { us: "calendar.zoho.com", au: "calendar.zoho.com.au" },
  contacts: { us: "contacts.zoho.com", au: "contacts.zoho.com.au" },
  workdrive: apiHosts,
  "workdrive-download": {
    us: "download.zoho.com", eu: "download.zoho.eu", in: "download.zoho.in", au: "download.zoho.com.au",
    jp: "download.zoho.jp", ca: "download.zohocloud.ca", sa: "files.zoho.sa", ae: "files.zoho.ae",
  },
  writer: apiHosts,
  sheet: { ...regionalHosts("sheet"), ae: "sheet.zoho.ae" },
  show: { ...regionalHosts("show"), ae: "show.zoho.ae" },
  cliq: regionalHosts("cliq"),
};
const PREFIX: Record<App, string> = {
  calendar: "/api/v1", "calendar-v2": "/api/v2", contacts: "/api/v1", workdrive: "/workdrive/api/v1", "workdrive-download": "/v1/workdrive/download",
  writer: "/writer/api/v1", sheet: "/api/v2", show: "/api/v1", cliq: "/api/v2",
};

export const zohoServiceAvailable = (dc: ZohoDc, service: ZohoService): boolean => service === "mail" || !!SERVICE_HOSTS[service][dc];

export const availableInRegion = (service: ZohoService) => (account: { sub: string; provider: string }) => {
  if (account.provider !== "zoho") return true;
  const dc = zohoDc(account.sub.split(":")[1]);
  return !!dc && zohoServiceAvailable(dc, service);
};

const serviceBase = (env: Env, service: ZohoService, dc: ZohoDc): string => {
  if (service === "mail") return `${zohoMailBase(env, dc)}/api`;
  if (!zohoServiceAvailable(dc, service)) throw new ZohoError(0, `Zoho ${service} is not available in this data centre`);
  return `https://${SERVICE_HOSTS[service][dc]}${PREFIX[service]}`;
};

type Envelope = { status?: { code?: number; description?: string }; data?: unknown; errorCode?: unknown; error_code?: unknown; status_code?: number; errors?: unknown; error?: unknown };
const SERVICE_LABEL = { mail: "Zoho Mail", contacts: "Zoho Contacts", calendar: "Zoho Calendar", "calendar-v2": "Zoho Calendar", workdrive: "Zoho WorkDrive",
  "workdrive-download": "Zoho WorkDrive", writer: "Zoho Writer", sheet: "Zoho Sheet", show: "Zoho Show", cliq: "Zoho Cliq" };
const ACCEPT: Partial<Record<ZohoService, string>> = { calendar: "application/json+large", workdrive: "application/vnd.api+json" };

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
    private tokens: Tokens,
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
    const uncertain = service === "mail" && method === "POST" && path === "messages" ? SEND_UNCONFIRMED
      : "Zoho did not confirm the change. Check the result before trying again.";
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
      const headers: Record<string, string> = { authorization: `${service === "cliq" ? "Bearer" : "Zoho-oauthtoken"} ${access.token}`, accept: opts.binary ? "*/*" : ACCEPT[service] ?? "application/json" };
      let body: BodyInit | undefined;
      if (opts.multipart) body = opts.multipart;
      else if (opts.form) body = new URLSearchParams(opts.form);
      else if (opts.raw !== undefined) {
        headers["content-type"] = "application/octet-stream";
        body = opts.raw;
      } else if (opts.body !== undefined) {
        headers["content-type"] = service === "workdrive" ? "application/vnd.api+json" : "application/json";
        body = JSON.stringify(opts.body);
      }
      let res: Response;
      let text: string;
      try {
        res = await providerFetch(this.env, url, { method, headers, body });
        if (res.ok && opts.binary) {
          const type = res.headers.get("content-type") ?? "";
          if (opts.maxBytes && Number(res.headers.get("content-length")) > opts.maxBytes) {
            await res.body?.cancel();
            throw new ZohoError(res.status, `Download exceeds the ${opts.maxBytes} byte limit.`);
          }
          const data = opts.maxBytes ? await readBytes(res, opts.maxBytes) : undefined;
          if (data?.truncated) throw new ZohoError(res.status, `Download exceeds the ${opts.maxBytes} byte limit.`);
          const bytes = data ? data.data.buffer as ArrayBuffer : await res.arrayBuffer();
          if (!res.headers.has("content-disposition") && service !== "mail" && /\bjson\b/i.test(type)) {
            const value = JSON.parse(new TextDecoder().decode(bytes));
            if (value?.error || value?.errors || value?.errorCode || value?.status?.code >= 400) {
              throw new ZohoError(res.status, `${SERVICE_LABEL[service]} returned a download error`);
            }
          }
          return { type, bytes } as T;
        }
        text = await res.text();
      } catch (error) {
        if (opts.once) throw new ZohoError(0, uncertain);
        throw error;
      }
      let json: Envelope | null = null;
      try {
        json = text ? (JSON.parse(text) as Envelope) : null;
      } catch {
        json = null;
      }
      const invalidToken = json?.errorCode === "INVALID_OAUTHTOKEN" || (json?.data as { errorCode?: unknown } | undefined)?.errorCode === "INVALID_OAUTHTOKEN";
      // providerFetch reports a 401 itself.
      if (invalidToken && res.status !== 401) {
        this.tokens.reject(access.token);
        if (res.ok) turnedAway(this.env, method, url);
      }
      const tokenRejected = res.status === 401 || invalidToken;
      if (tokenRejected && !refreshed && mayRetry) {
        refreshed = true;
        continue;
      }
      const status = tokenRejected ? 401 : res.status;
      const detail = service === "mail" ? errorText(status, json) : `${SERVICE_LABEL[service]} ${status}`;
      if (opts.once && res.status >= 500) throw new ZohoError(res.status, `${detail}. ${uncertain}`);
      const limited = res.status === 429 || ((res.status === 400 || res.status === 500) && THROTTLE_TEXT.test(detail) && !NON_REQUEST_LIMIT.test(detail));
      if (limited) {
        if (throttled) throw new ZohoError(res.status, res.status === 429 && service === "mail" ? THROTTLE_MESSAGE : detail);
        throttled = true;
        const after = res.headers.get("retry-after");
        const wait = after !== null && after.trim() !== "" && Number.isFinite(Number(after)) ? Math.min(Math.max(Number(after), 0), 5) : 2;
        await new Promise((r) => setTimeout(r, wait * 1000));
        if (!refreshed) rejected = undefined;
        continue;
      }
      // A refused token can also come back with HTTP 200 and an error code in the envelope.
      if (!res.ok || tokenRejected) throw new ZohoError(status, detail);
      if (res.status === 204 && opts.once) return { status_code: 204 } as T;
      if (service === "contacts" && method === "GET" && json?.status_code === 404) throw new ZohoNothingFound(404, `${SERVICE_LABEL[service]} 404`);
      const errors = json?.errors;
      if (!json || typeof json !== "object" || Array.isArray(json) || json.error || json.errorCode || json.error_code || (json.status_code ?? 0) >= 400 ||
          (errors !== undefined && (!Array.isArray(errors) || errors.length > 0)) || (json.status?.code ?? 0) >= 400 ||
          /^(error|failure|failed)$/i.test(String(json.status))) {
        throw new ZohoError(res.status, opts.once ? uncertain : `${SERVICE_LABEL[service]} returned an invalid or error response`);
      }
      if (service !== "mail") return json as T;
      // Actions such as updatemessage answer with a status and no data.
      return (json?.data ?? {}) as T;
    }
  }
}
