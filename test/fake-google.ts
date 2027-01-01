// Fake Google for tests: Google's sign-in and token endpoints and the Gmail API, answered by msw handlers with no network.
// Tests set mailboxes and failures on `fake`, call fake.reset() between tests, and read fake.calls to see what the server sent.
// The access token carries the mailbox address, which is how a handler finds the mailbox. Unmocked requests throw. All values are fake.
import { HttpResponse, getResponse, http } from "msw";

const enc = (s: string) => btoa(unescape(encodeURIComponent(s))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");

export const CLIENT_ID = "test-client.apps.googleusercontent.com";
export const OWNER = "owner@example.test";

export interface MsgSpec {
  id: string;
  threadId: string;
  from: string;
  to: string;
  cc?: string;
  subject: string;
  body: string;
  messageId: string;
  references?: string;
  labels?: string[];
  date?: string;
}

export function gmailMessage(m: MsgSpec) {
  const headers = [
    { name: "From", value: m.from },
    { name: "To", value: m.to },
    ...(m.cc ? [{ name: "Cc", value: m.cc }] : []),
    { name: "Subject", value: m.subject },
    { name: "Date", value: m.date ?? "Mon, 23 Nov 2026 09:00:00 +0000" },
    { name: "Message-ID", value: m.messageId },
    ...(m.references ? [{ name: "References", value: m.references }] : []),
  ];
  return {
    id: m.id,
    threadId: m.threadId,
    internalDate: String(Date.parse(m.date ?? "Mon, 23 Nov 2026 09:00:00 +0000")),
    labelIds: m.labels ?? ["INBOX"],
    snippet: m.body.slice(0, 40),
    payload: {
      mimeType: "multipart/mixed",
      headers,
      parts: [
        { mimeType: "text/plain", filename: "", body: { data: enc(m.body), size: m.body.length } },
        { mimeType: "application/pdf", filename: "invoice.pdf", body: { attachmentId: "att1", size: 1200 } },
      ],
    },
  };
}

export const fake = {
  invalidGrant: new Set<string>(),
  gmailDown: new Set<string>(),
  mailboxes: {} as Record<string, ReturnType<typeof gmailMessage>[][]>,
  codes: {} as Record<string, { sub: string; email: string; scope: string; refresh?: string; emailVerified?: boolean }>,
  // kind "token" marks a refresh-token request to the OAuth endpoint; everything else is a Gmail call.
  calls: [] as { method: string; path: string; body: unknown; auth: string; kind: "gmail" | "token" }[],
  unauthorized: new Set<string>(),
  revoked: [] as string[],
  attachmentSize: 1200,
  // MIME tree of every stored draft below its headers, as format=full returns it.
  draftBody: {} as Record<string, unknown>,
  revokeFails: false,
  // Number of upcoming refresh requests to answer with a transient 500.
  tokenFailures: 0,
  // When set, refresh requests wait for it before answering.
  tokenGate: null as Promise<void> | null,
  // Audience of issued id_tokens: the client id the server is expected to use.
  clientId: CLIENT_ID,
  // Client credentials presented on each token endpoint request.
  clientAuth: [] as { id: string; secret: string }[],
  reset() {
    this.clientId = CLIENT_ID;
    this.clientAuth = [];
    this.revokeFails = false;
    this.tokenFailures = 0;
    this.tokenGate = null;
    this.invalidGrant.clear();
    this.gmailDown.clear();
    this.unauthorized.clear();
    this.mailboxes = {};
    this.codes = {};
    this.calls = [];
    this.revoked = [];
    this.attachmentSize = 1200;
    this.draftBody = { mimeType: "text/plain", body: { data: enc("draft text"), size: 10 } };
  },
};

export const idToken = (claims: Record<string, unknown>) =>
  `${enc(JSON.stringify({ alg: "none" }))}.${enc(JSON.stringify({ iss: "https://accounts.google.com", aud: fake.clientId, exp: Math.floor(Date.now() / 1000) + 3600, email_verified: true, ...claims }))}.sig`;

const mailboxFor = (req: Request) => {
  const auth = req.headers.get("authorization") ?? "";
  return { auth, email: auth.replace("Bearer at-rt-", "") };
};

const handlers = [
  http.post("https://oauth.test/token", async ({ request }) => {
    const form = await request.formData();
    fake.clientAuth.push({ id: String(form.get("client_id") ?? ""), secret: String(form.get("client_secret") ?? "") });
    if (form.get("grant_type") === "refresh_token") {
      const rt = String(form.get("refresh_token") ?? "");
      fake.calls.push({ method: "POST", path: "token", body: undefined, auth: rt.replace("rt-", ""), kind: "token" });
      if (fake.tokenGate) await fake.tokenGate;
      if (fake.tokenFailures > 0) {
        fake.tokenFailures--;
        return HttpResponse.json({ error: "backend_error" }, { status: 500 });
      }
      if (fake.invalidGrant.has(rt)) return HttpResponse.json({ error: "invalid_grant", error_description: "Token has been expired or revoked." }, { status: 400 });
      return HttpResponse.json({ access_token: `at-${rt}`, expires_in: 3600, scope: "x", token_type: "Bearer" });
    }
    const c = fake.codes[String(form.get("code") ?? "")];
    if (!c) return HttpResponse.json({ error: "invalid_grant" }, { status: 400 });
    return HttpResponse.json({
      access_token: `at-${c.refresh ?? "none"}`,
      expires_in: 3600,
      refresh_token: c.refresh,
      scope: c.scope,
      id_token: idToken({ sub: c.sub, email: c.email, email_verified: c.emailVerified ?? true }),
    });
  }),
  http.post("https://oauth.test/revoke", async ({ request }) => {
    if (fake.revokeFails) return HttpResponse.json({ error: "server_error" }, { status: 500 });
    fake.revoked.push(String((await request.formData()).get("token") ?? ""));
    return HttpResponse.json({});
  }),
  http.all(/^https:\/\/gmail\.test\/gmail\/v1\/users\/me\/(.*)$/, async ({ request }) => {
    const url = new URL(request.url);
    const path = url.pathname.replace("/gmail/v1/users/me/", "");
    const { auth, email } = mailboxFor(request as unknown as Request);
    const text = request.method === "GET" || request.method === "DELETE" ? "" : await request.text();
    const body = text ? JSON.parse(text) : undefined;
    fake.calls.push({ method: request.method, path: path + url.search, body, auth: email, kind: "gmail" });
    if (fake.unauthorized.has(email)) return HttpResponse.json({ error: { message: "invalid credentials" } }, { status: 401 });
    if (fake.gmailDown.has(email)) return HttpResponse.json({ error: { message: "backend error" } }, { status: 500 });
    if (path === "profile") return HttpResponse.json({ emailAddress: email, messagesTotal: 1, threadsTotal: 1, historyId: "1" });
    const threads = fake.mailboxes[email] ?? [];
    if (path === "threads" && request.method === "GET") {
      const max = Number(url.searchParams.get("maxResults") ?? 100);
      return HttpResponse.json({ threads: threads.slice(0, max).map((t) => ({ id: t[0].threadId })), ...(threads.length > max ? { nextPageToken: "next" } : {}) });
    }
    if (path === "messages" && request.method === "GET") {
      const q = url.searchParams.get("q") ?? "";
      const label = /in:sent/.test(q) ? "SENT" : "INBOX";
      const after = Number(/after:(\d+)/.exec(q)?.[1] ?? 0) * 1000;
      const max = Number(url.searchParams.get("maxResults") ?? 100);
      const hits = threads
        .flat()
        .filter((x) => x.labelIds.includes(label) && Number(x.internalDate) > after)
        .sort((a, b) => Number(b.internalDate) - Number(a.internalDate));
      const offset = Number(url.searchParams.get("pageToken") ?? 0);
      const page = hits.slice(offset, offset + max);
      return HttpResponse.json({ messages: page.map((x) => ({ id: x.id, threadId: x.threadId })), ...(hits.length > offset + max ? { nextPageToken: String(offset + max) } : {}) });
    }
    let m = /^threads\/([^/]+)$/.exec(path);
    if (m) {
      const t = threads.find((x) => x[0].threadId === m![1]);
      return t ? HttpResponse.json({ id: m[1], messages: t }) : HttpResponse.json({ error: { message: "not found" } }, { status: 404 });
    }
    m = /^messages\/([^/]+)\/attachments\/(.+)$/.exec(path);
    if (m) return HttpResponse.json({ size: fake.attachmentSize, data: enc("hello attachment") });
    m = /^messages\/([^/]+)$/.exec(path);
    if (m) {
      const hit = threads.flat().find((x) => x.id === m![1]);
      return hit ? HttpResponse.json(hit) : HttpResponse.json({ error: { message: "not found" } }, { status: 404 });
    }
    if (path === "labels") return HttpResponse.json({ labels: [{ id: "Label_7", name: "Clients", type: "user" }, ...["INBOX", "UNREAD", "STARRED", "IMPORTANT", "SPAM", "TRASH", "SENT", "DRAFT"].map((id) => ({ id, name: id, type: "system" }))] });
    if (/^threads\/[^/]+\/(modify|trash|untrash)$/.test(path)) return HttpResponse.json({ id: "t1" });
    if (path === "drafts" && request.method === "POST") return HttpResponse.json({ id: "d1", message: { id: "m-d1", threadId: body?.message?.threadId ?? "t-new" } });
    if (path === "drafts/send") return HttpResponse.json({ id: "sent1", threadId: "t1" });
    if ((m = /^drafts\/([^/]+)$/.exec(path))) {
      if (request.method === "PUT") return HttpResponse.json({ id: m[1], message: { id: "m-d1", threadId: body?.message?.threadId } });
      if (request.method === "DELETE") return HttpResponse.json({});
      // format=metadata gives the headers only; the parts come with format=full.
      const tree = url.searchParams.get("format") === "metadata" ? {} : fake.draftBody;
      return HttpResponse.json({ id: m[1], message: { id: "m-d1", threadId: "t1", payload: { headers: [{ name: "To", value: "bob@example.test" }, { name: "Subject", value: "Re: Hello" }, { name: "In-Reply-To", value: "<orig@example.test>" }, { name: "References", value: "<orig@example.test>" }], ...tree } } });
    }
    if (path === "settings/filters") return HttpResponse.json({ filter: [] });
    return HttpResponse.json({ error: { message: `unhandled ${path}` } }, { status: 404 });
  }),
];

// Other fakes (test/fake-microsoft.ts) add their handlers here; they are matched after the Google ones.
export function useHandlers(...more: typeof handlers) {
  for (const h of more) if (!handlers.includes(h)) handlers.push(h);
}

let installed = false;
export function installFake() {
  if (installed) return;
  installed = true;
  globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const req = new Request(input, init);
    const res = await getResponse(handlers, req);
    if (!res) throw new Error(`Unmocked request: ${req.method} ${req.url}`);
    return res;
  };
}

export function rawOf(call: { body: any }): string {
  const raw = call.body.message.raw as string;
  const bin = atob(raw.replace(/-/g, "+").replace(/_/g, "/"));
  return decodeURIComponent(escape(bin));
}
