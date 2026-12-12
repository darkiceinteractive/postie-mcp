// Fake Google for tests: Google's sign-in and token endpoints, the Gmail API and the Calendar API, answered by msw handlers with no network.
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

// A Drive file or folder as the fake stores it. `content` is what a download returns and what a Docs export returns as text.
export interface DriveSpec {
  id: string;
  name: string;
  mimeType: string;
  parents?: string[];
  // Overrides the size reported for the file; by default it is the length of `content`.
  size?: string;
  content?: string;
  trashed?: boolean;
  shared?: boolean;
  ownedByMe?: boolean;
  owners?: { emailAddress?: string; displayName?: string }[];
  permissions?: { id: string; type: string; role: string; emailAddress?: string; domain?: string }[];
}

const driveJson = (f: DriveSpec, fields: string) => {
  const { content, trashed, permissions, size, ...rest } = f;
  return {
    createdTime: "2026-11-23T09:00:00.000Z",
    modifiedTime: "2026-11-24T09:00:00.000Z",
    webViewLink: `https://drive.example.test/${f.id}`,
    ownedByMe: true,
    shared: false,
    owners: [{ emailAddress: OWNER, displayName: "Owner" }],
    ...rest,
    ...(f.mimeType === "application/vnd.google-apps.folder" ? {} : { size: size ?? String(new TextEncoder().encode(content ?? "").length) }),
    ...(fields.includes("permissions") ? { permissions: permissions ?? [] } : {}),
  };
};

// The two parts of a multipart/related upload: the JSON metadata and the media.
function parseUpload(raw: Uint8Array, contentType: string) {
  const text = Array.from(raw, (b) => String.fromCharCode(b)).join("");
  const boundary = /boundary=(.+)$/.exec(contentType)![1];
  const [meta, media] = text.split(`--${boundary}`).slice(1, -1).map((part) => {
    const at = part.indexOf("\r\n\r\n");
    return { headers: part.slice(0, at), body: part.slice(at + 4, -2) };
  });
  const bytes = Uint8Array.from(media.body, (c) => c.charCodeAt(0));
  return {
    metadata: JSON.parse(new TextDecoder().decode(Uint8Array.from(meta.body, (c) => c.charCodeAt(0)))),
    mediaType: /content-type: *(.+)/i.exec(media.headers)?.[1] ?? "",
    media: new TextDecoder().decode(bytes),
  };
}

export interface FakeCalendarEvent {
  id: string;
  status?: string;
  summary?: string;
  description?: string;
  location?: string;
  start: { date?: string; dateTime?: string; timeZone?: string };
  end: { date?: string; dateTime?: string; timeZone?: string };
  attendees?: { email: string; displayName?: string; responseStatus?: string; self?: boolean; organizer?: boolean; comment?: string }[];
  organizer?: { email: string; displayName?: string; self?: boolean };
  recurrence?: string[];
  htmlLink?: string;
}

export interface FakeCalendar {
  id: string;
  summary: string;
  primary?: boolean;
  accessRole: "freeBusyReader" | "reader" | "writer" | "owner";
  timeZone: string;
  events: FakeCalendarEvent[];
}

export const fake = {
  // Calendars of each mailbox, found through the address in the access token like mailboxes. "primary" is the calendar with primary set.
  calendars: {} as Record<string, FakeCalendar[]>,
  calendarDown: new Set<string>(),
  // Calendars per calendarList page, so a test can make the list span pages.
  calendarPageSize: 250,
  eventSeq: 0,
  // Drive files by mailbox address. Tests fill it; the Drive handlers read and change it.
  drive: {} as Record<string, DriveSpec[]>,
  driveSeq: 0,
  driveDown: new Set<string>(),
  // Drive requests whose path and query contain one of these get a single 401; the entry is then removed.
  driveUnauthorizedOnce: new Set<string>(),
  invalidGrant: new Set<string>(),
  gmailDown: new Set<string>(),
  mailboxes: {} as Record<string, ReturnType<typeof gmailMessage>[][]>,
  codes: {} as Record<string, { sub: string; email: string; scope: string; refresh?: string; emailVerified?: boolean }>,
  // kind "token" marks a refresh-token request to the OAuth endpoint; everything else is a Gmail call.
  calls: [] as { method: string; path: string; body: unknown; auth: string; kind: "gmail" | "token" | "calendar" | "drive" }[],
  unauthorized: new Set<string>(),
  revoked: [] as string[],
  attachmentSize: 1200,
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
    this.driveDown.clear();
    this.driveUnauthorizedOnce.clear();
    this.drive = {};
    this.driveSeq = 0;
    this.unauthorized.clear();
    this.mailboxes = {};
    this.calendars = {};
    this.calendarDown.clear();
    this.calendarPageSize = 250;
    this.eventSeq = 0;
    this.codes = {};
    this.calls = [];
    this.revoked = [];
    this.attachmentSize = 1200;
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
  // The Calendar API. Tests set GOOGLE_API_BASE to https://gapi.test (vitest.config.ts), so requests reach it through the override.
  http.all(/^https:\/\/gapi\.test\/calendar\/v3\/(.*)$/, async ({ request }) => {
    const url = new URL(request.url);
    const path = url.pathname.replace("/calendar/v3/", "");
    const { auth, email } = mailboxFor(request as unknown as Request);
    const text = request.method === "GET" || request.method === "DELETE" ? "" : await request.text();
    const body = text ? JSON.parse(text) : undefined;
    fake.calls.push({ method: request.method, path: path + url.search, body, auth: email, kind: "calendar" });
    if (fake.unauthorized.has(email)) return HttpResponse.json({ error: { message: "invalid credentials" } }, { status: 401 });
    if (fake.calendarDown.has(email)) return HttpResponse.json({ error: { message: "backend error" } }, { status: 500 });
    const calendars = fake.calendars[email] ?? [];
    const find = (id: string) => (id === "primary" ? calendars.find((c) => c.primary) : calendars.find((c) => c.id === id));
    const notFound = () => HttpResponse.json({ error: { message: "Not Found", errors: [{ reason: "notFound" }] } }, { status: 404 });
    const when = (t: { date?: string; dateTime?: string }) => Date.parse(t.dateTime ?? t.date ?? "");

    if (path === "users/me/calendarList") {
      const offset = Number(url.searchParams.get("pageToken") ?? 0);
      const page = calendars.slice(offset, offset + fake.calendarPageSize);
      return HttpResponse.json({
        items: page.map((c) => ({ id: c.id, summary: c.summary, primary: c.primary, accessRole: c.accessRole, timeZone: c.timeZone })),
        ...(calendars.length > offset + fake.calendarPageSize ? { nextPageToken: String(offset + fake.calendarPageSize) } : {}),
      });
    }

    if (path === "freeBusy" && request.method === "POST") {
      const min = Date.parse(body.timeMin);
      const max = Date.parse(body.timeMax);
      const out: Record<string, unknown> = {};
      for (const item of body.items as { id: string }[]) {
        const c = find(item.id);
        out[item.id] = c
          ? {
              busy: c.events
                .filter((e) => e.status !== "cancelled" && when(e.end) > min && when(e.start) < max)
                .map((e) => ({ start: new Date(when(e.start)).toISOString(), end: new Date(when(e.end)).toISOString() })),
            }
          : { errors: [{ domain: "global", reason: "notFound" }] };
      }
      return HttpResponse.json({ kind: "calendar#freeBusy", timeMin: body.timeMin, timeMax: body.timeMax, calendars: out });
    }

    const m = /^calendars\/([^/]+)\/events(?:\/([^/]+))?$/.exec(path);
    if (!m) return HttpResponse.json({ error: { message: `unhandled ${path}` } }, { status: 404 });
    const cal = find(decodeURIComponent(m[1]));
    if (!cal) return notFound();
    const eventId = m[2] ? decodeURIComponent(m[2]) : undefined;

    if (!eventId && request.method === "GET") {
      const min = Date.parse(url.searchParams.get("timeMin") ?? "");
      const max = Date.parse(url.searchParams.get("timeMax") ?? "");
      const q = (url.searchParams.get("q") ?? "").toLowerCase();
      const maxResults = Number(url.searchParams.get("maxResults") ?? 250);
      const items = cal.events
        .filter((e) => e.status !== "cancelled" && when(e.end) > min && when(e.start) < max)
        .filter((e) => !q || [e.summary, e.description, e.location].some((v) => v?.toLowerCase().includes(q)))
        .sort((a, b) => when(a.start) - when(b.start))
        .slice(0, maxResults);
      return HttpResponse.json({ kind: "calendar#events", timeZone: cal.timeZone, items });
    }

    if (!eventId && request.method === "POST") {
      const id = `ev${++fake.eventSeq}`;
      const attendees = (body.attendees as { email: string }[] | undefined)?.map((a) => ({ ...a, responseStatus: "needsAction" }));
      const event: FakeCalendarEvent = {
        ...body,
        id,
        status: "confirmed",
        htmlLink: `https://calendar.test/event?eid=${id}`,
        organizer: { email: cal.id, self: true },
        ...(attendees ? { attendees: [{ email: cal.id, self: true, organizer: true, responseStatus: "accepted" }, ...attendees] } : {}),
      };
      cal.events.push(event);
      return HttpResponse.json(event);
    }

    const event = cal.events.find((e) => e.id === eventId);
    if (!event) return notFound();
    if (request.method === "GET") return HttpResponse.json(event);
    if (request.method === "DELETE") {
      cal.events.splice(cal.events.indexOf(event), 1);
      return new HttpResponse(null, { status: 204 });
    }
    if (request.method === "PATCH") {
      const { attendeesOmitted, ...rest } = body;
      for (const [key, value] of Object.entries(rest)) {
        if (value === null) delete (event as unknown as Record<string, unknown>)[key];
        else if (key === "start" || key === "end") {
          // A patched time replaces the stored one; a null member removes that member.
          (event as unknown as Record<string, unknown>)[key] = Object.fromEntries(Object.entries(value as object).filter(([, v]) => v !== null));
        } else if (key === "attendees" && attendeesOmitted) {
          // With attendeesOmitted only the answers of the attendees sent are applied.
          for (const a of value as { email: string }[]) {
            const stored = event.attendees?.find((x) => x.email === a.email);
            if (stored) Object.assign(stored, a);
          }
        } else (event as unknown as Record<string, unknown>)[key] = value;
      }
      return HttpResponse.json(event);
    }
    return HttpResponse.json({ error: { message: `unhandled ${request.method} ${path}` } }, { status: 405 });
  }),
  http.all(/^https:\/\/www\.googleapis\.com\/(?:upload\/)?drive\/v3\/(.*)$/, async ({ request }) => {
    const url = new URL(request.url);
    const upload = url.pathname.startsWith("/upload/");
    const path = url.pathname.replace(/^(\/upload)?\/drive\/v3\//, "");
    const { auth, email } = mailboxFor(request as unknown as Request);
    const fields = url.searchParams.get("fields") ?? "";
    let body: unknown;
    if (upload) body = parseUpload(new Uint8Array(await request.arrayBuffer()), request.headers.get("content-type") ?? "");
    else {
      const text = request.method === "GET" || request.method === "DELETE" ? "" : await request.text();
      body = text ? JSON.parse(text) : undefined;
    }
    fake.calls.push({ method: request.method, path: (upload ? "upload/" : "") + path + url.search, body, auth: email, kind: "drive" });
    if (fake.unauthorized.has(email)) return HttpResponse.json({ error: { message: "invalid credentials" } }, { status: 401 });
    const once = [...fake.driveUnauthorizedOnce].find((s) => (path + url.search).includes(s));
    if (once !== undefined) {
      fake.driveUnauthorizedOnce.delete(once);
      return HttpResponse.json({ error: { message: "invalid credentials" } }, { status: 401 });
    }
    if (fake.driveDown.has(email)) return HttpResponse.json({ error: { message: "backend error" } }, { status: 500 });
    const files = (fake.drive[email] ??= []);
    const notFound = (id: string) => HttpResponse.json({ error: { message: `File not found: ${id}.` } }, { status: 404 });
    const create = (spec: Omit<DriveSpec, "id">) => {
      const f: DriveSpec = { id: `new-${++fake.driveSeq}`, ...spec };
      files.push(f);
      return f;
    };

    if (path === "files" && request.method === "GET") {
      const q = url.searchParams.get("q") ?? "";
      const lit = String.raw`'((?:\\.|[^'\\])*)'`;
      const unquote = (s: string) => s.replace(/\\(.)/g, "$1");
      const words = new RegExp(`fullText contains ${lit}`).exec(q)?.[1];
      const parent = new RegExp(`${lit} in parents`).exec(q)?.[1];
      const hits = files.filter(
        (f) =>
          !(/trashed = false/.test(q) && f.trashed) &&
          (parent === undefined || (f.parents ?? ["root"]).includes(unquote(parent))) &&
          (words === undefined || `${f.name}\n${f.content ?? ""}`.toLowerCase().includes(unquote(words).toLowerCase())),
      );
      const max = Number(url.searchParams.get("pageSize") ?? 100);
      return HttpResponse.json({ files: hits.slice(0, max).map((f) => driveJson(f, fields)), ...(hits.length > max ? { nextPageToken: "next" } : {}) });
    }
    if (upload) {
      const u = body as ReturnType<typeof parseUpload>;
      const f = create({ name: u.metadata.name, mimeType: u.mediaType, parents: u.metadata.parents ?? ["root"], content: u.media });
      return HttpResponse.json(driveJson(f, fields));
    }
    if (path === "files" && request.method === "POST") {
      const b = body as { name: string; mimeType: string; parents?: string[] };
      return HttpResponse.json(driveJson(create({ name: b.name, mimeType: b.mimeType, parents: b.parents ?? ["root"] }), fields));
    }
    let m = /^files\/([^/]+)\/export$/.exec(path);
    if (m) {
      const f = files.find((x) => x.id === m![1]);
      if (!f) return notFound(m[1]);
      if (!f.mimeType.startsWith("application/vnd.google-apps.")) return HttpResponse.json({ error: { message: "Export only supports Docs Editors files." } }, { status: 403 });
      const type = url.searchParams.get("mimeType") ?? "";
      return new HttpResponse(type === "application/pdf" ? "%PDF-fake" : (f.content ?? ""), { headers: { "content-type": type } });
    }
    m = /^files\/([^/]+)\/permissions$/.exec(path);
    if (m && request.method === "POST") {
      const f = files.find((x) => x.id === m![1]);
      if (!f) return notFound(m[1]);
      const b = body as { type: string; role: string; emailAddress?: string };
      const perm = { id: `perm-${++fake.driveSeq}`, ...b };
      (f.permissions ??= []).push(perm);
      f.shared = true;
      return HttpResponse.json({ id: perm.id });
    }
    m = /^files\/([^/]+)$/.exec(path);
    if (m) {
      const f = files.find((x) => x.id === m![1]);
      if (!f) return notFound(m[1]);
      if (request.method === "DELETE") {
        files.splice(files.indexOf(f), 1);
        return new HttpResponse(null, { status: 204 });
      }
      if (request.method === "PATCH") {
        const b = body as { name?: string; trashed?: boolean };
        if (b.name !== undefined) f.name = b.name;
        if (b.trashed !== undefined) f.trashed = b.trashed;
        const remove = new Set((url.searchParams.get("removeParents") ?? "").split(",").filter(Boolean));
        const add = url.searchParams.get("addParents");
        if (add || remove.size) f.parents = [...(f.parents ?? []).filter((p) => !remove.has(p)), ...(add ? [add] : [])];
        return HttpResponse.json(driveJson(f, fields));
      }
      if (url.searchParams.get("alt") === "media") {
        if (f.mimeType.startsWith("application/vnd.google-apps.")) return HttpResponse.json({ error: { message: "Only files with binary content can be downloaded." } }, { status: 403 });
        return new HttpResponse(f.content ?? "", { headers: { "content-type": f.mimeType } });
      }
      return HttpResponse.json(driveJson(f, fields));
    }
    return HttpResponse.json({ error: { message: `unhandled ${path}` } }, { status: 404 });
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
    if (path === "labels") return HttpResponse.json({ labels: [{ id: "Label_7", name: "Clients", type: "user" }, { id: "INBOX", name: "INBOX", type: "system" }] });
    if (/^threads\/[^/]+\/(modify|trash|untrash)$/.test(path)) return HttpResponse.json({ id: "t1" });
    if (path === "drafts" && request.method === "POST") return HttpResponse.json({ id: "d1", message: { id: "m-d1", threadId: body?.message?.threadId ?? "t-new" } });
    if (path === "drafts/send") return HttpResponse.json({ id: "sent1", threadId: "t1" });
    if ((m = /^drafts\/([^/]+)$/.exec(path))) {
      if (request.method === "PUT") return HttpResponse.json({ id: m[1], message: { id: "m-d1", threadId: body?.message?.threadId } });
      if (request.method === "DELETE") return HttpResponse.json({});
      return HttpResponse.json({ id: m[1], message: { id: "m-d1", threadId: "t1", payload: { headers: [{ name: "To", value: "bob@example.test" }, { name: "Subject", value: "Re: Hello" }, { name: "In-Reply-To", value: "<orig@example.test>" }, { name: "References", value: "<orig@example.test>" }] } } });
    }
    if (path === "settings/filters") return HttpResponse.json({ filter: [] });
    return HttpResponse.json({ error: { message: `unhandled ${path}` } }, { status: 404 });
  }),
];

// Other fakes (test/fake-microsoft.ts) add their handlers here; they are matched after the Google ones.
export function useHandlers(...more: typeof handlers) {
  for (const h of more) if (!handlers.includes(h)) handlers.push(h);
}

export function registerGoogleArea(...routes: typeof handlers) {
  handlers.unshift(...routes);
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
