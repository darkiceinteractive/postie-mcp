import type { Env } from "./env";
import { type AccessToken, TokenCache } from "./gmail";
import { graphBase } from "./microsoft";

export class GraphError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

type Query = Record<string, string | number | undefined>;

export interface Folders {
  inbox: string;
  archive: string;
  junkemail: string;
  deleteditems: string;
  sentitems: string;
  drafts: string;
}

export const FOLDER_NAMES = ["inbox", "archive", "junkemail", "deleteditems", "sentitems", "drafts"] as const;

export class GraphClient {
  private used = false;

  constructor(
    private env: Env,
    private tokens: TokenCache,
    // Folder ids never change, so the Hub keeps them per account across calls.
    private folderCache: { value?: Folders },
    private retryOn401 = true,
  ) {}

  // `path` is relative to /me unless it starts with "/" (then relative to /v1.0); "" is /me itself.
  async request<T = any>(method: string, path: string, opts: { query?: Query; body?: unknown; textBody?: boolean } = {}): Promise<T> {
    const url = new URL(`${graphBase(this.env)}/v1.0${path.startsWith("/") ? path : path ? `/me/${path}` : "/me"}`);
    for (const [k, v] of Object.entries(opts.query ?? {})) if (v !== undefined) url.searchParams.set(k, String(v));
    // As in GmailClient: only a client's first call may retry, so follow-up calls cannot each add a refresh.
    const mayRetry = this.retryOn401 && !this.used;
    this.used = true;
    let rejected: AccessToken | undefined;
    for (let attempt = 0; ; attempt++) {
      const access = await this.tokens.get(rejected);
      rejected = access;
      const headers: Record<string, string> = { authorization: `Bearer ${access.token}` };
      if (opts.body !== undefined) headers["content-type"] = "application/json";
      if (opts.textBody) headers.prefer = 'outlook.body-content-type="text"';
      const res = await fetch(url, { method, headers, body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined });
      if (res.status === 401 && attempt === 0 && mayRetry) continue;
      if (!res.ok) {
        const data = (await res.json().catch(() => null)) as { error?: { message?: string } } | null;
        throw new GraphError(res.status, data?.error?.message ?? `Microsoft Graph ${res.status}`);
      }
      if (res.status === 202 || res.status === 204) return {} as T;
      return (await res.json().catch(() => ({}))) as T;
    }
  }

  // One $batch call looks up every well-known folder id, so it costs one subrequest the first time and none after.
  async folders(): Promise<Folders> {
    if (this.folderCache.value) return this.folderCache.value;
    const res = await this.request<{ responses?: { id: string; status: number; body?: { id?: string } }[] }>("POST", "/$batch", {
      body: { requests: FOLDER_NAMES.map((name) => ({ id: name, method: "GET", url: `/me/mailFolders/${name}?$select=id` })) },
    });
    const out: Partial<Folders> = {};
    for (const r of res.responses ?? []) {
      if (r.status === 200 && typeof r.body?.id === "string" && (FOLDER_NAMES as readonly string[]).includes(r.id)) out[r.id as keyof Folders] = r.body.id;
    }
    // A mailbox without an Archive folder (some older ones) still works; archive then falls back to the well-known name.
    const value: Folders = { inbox: "", archive: "", junkemail: "", deleteditems: "", sentitems: "", drafts: "", ...out };
    if (value.inbox) this.folderCache.value = value;
    return value;
  }
}
