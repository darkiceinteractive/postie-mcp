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
  // In a shared drive. Drive then needs supportsAllDrives and reports no owner, shared state or permissions.
  driveId?: string;
  // False for a file the account can only view or comment on: Drive then withholds permissions.
  canShare?: boolean;
  // Served by a download in place of `content`, for bytes that are not UTF-8.
  bytes?: Uint8Array<ArrayBuffer>;
}

// Drive counts a file as trashed when it or any folder above it is.
const driveTrashed = (files: DriveSpec[], f: DriveSpec): boolean =>
  !!f.trashed || (f.parents ?? []).some((p) => files.some((up) => up.id === p && driveTrashed(files, up)));

const driveJson = (files: DriveSpec[], f: DriveSpec, fields: string) => {
  const { content, trashed, permissions, size, canShare, bytes, ...rest } = f;
  const json = {
    createdTime: "2026-11-23T09:00:00.000Z",
    modifiedTime: "2026-11-24T09:00:00.000Z",
    webViewLink: `https://drive.example.test/${f.id}`,
    ownedByMe: true,
    shared: false,
    owners: [{ emailAddress: OWNER, displayName: "Owner" }],
    ...rest,
    ...(f.mimeType === "application/vnd.google-apps.folder" ? {} : { size: size ?? String(new TextEncoder().encode(content ?? "").length) }),
    ...(fields.includes("trashed") ? { trashed: driveTrashed(files, f) } : {}),
    ...(fields.includes("permissions") && canShare !== false ? { permissions: permissions ?? [] } : {}),
  };
  if (!f.driveId) return json;
  const { ownedByMe, shared, owners, permissions: _permissions, ...inDrive } = json as typeof json & { permissions?: unknown };
  return inDrive;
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
  attendeesOmitted?: boolean;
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
/** A People API Person as the fake stores it. Build one with personFixture(). */
export interface FakePerson {
  resourceName: string;
  etag: string;
  metadata: { sources: { type: string; id: string; etag: string; updateTime: string }[] };
  [field: string]: unknown;
}

export interface PersonSpec {
  // Id without the resource prefix, for example "c1".
  id: string;
  name?: string;
  given?: string;
  family?: string;
  emails?: string[];
  phones?: { value: string; type?: string }[];
  company?: string;
  title?: string;
  addresses?: string[];
  // Pass year 0 for a birthday without a year.
  birthday?: { year: number; month: number; day: number };
  notes?: string;
  groups?: string[];
  // "other" makes an Other contact, which has only names, emails and phones.
  kind?: "saved" | "other";
  // A linked Google profile: its name and organisation are merged into the person, with source PROFILE, listed before the contact's own
  // (Google does not promise the primary comes first). With primary, the profile's values are the primary ones instead of the contact's.
  profile?: { given?: string; family?: string; company?: string; title?: string; primary?: boolean };
}

// Field metadata as the People API returns it on a merged person: which source the value came from, and whether it is the primary one.
const fieldMeta = (type: string, id: string, primary: boolean) => ({ primary, source: { type, id } });

/** A saved contact (people/<id>) or, with kind "other", an Other contact (otherContacts/<id>). */
export function personFixture(s: PersonSpec): FakePerson {
  const other = s.kind === "other";
  const etag = `etag-${s.id}-1`;
  const p: FakePerson = {
    resourceName: `${other ? "otherContacts" : "people"}/${s.id}`,
    etag,
    metadata: { sources: [{ type: other ? "OTHER_CONTACT" : "CONTACT", id: s.id, etag, updateTime: "2026-11-20T01:02:03.000Z" }] },
  };
  // One primary per field: the profile's where it is primary and has a value for that field, else the contact's own.
  const pr = s.profile;
  const own = (profileHas: unknown) => fieldMeta(other ? "OTHER_CONTACT" : "CONTACT", s.id, !(pr?.primary && profileHas));
  if (s.name || s.given || s.family) p.names = [{ metadata: own(pr?.given || pr?.family), displayName: s.name ?? [s.given, s.family].filter(Boolean).join(" "), givenName: s.given, familyName: s.family }];
  if (s.emails) p.emailAddresses = s.emails.map((value) => ({ value }));
  if (s.phones) p.phoneNumbers = s.phones.map((x) => ({ value: x.value, type: x.type ?? "other" }));
  if (other) return p;
  if (s.company || s.title) p.organizations = [{ metadata: own(pr?.company || pr?.title), name: s.company, title: s.title }];
  if (s.profile) {
    const pid = `profile-${s.id}`;
    p.metadata.sources.push({ type: "PROFILE", id: pid, etag: `etag-${pid}`, updateTime: "2026-11-20T01:02:03.000Z" });
    const { given, family, company, title } = s.profile;
    const meta = fieldMeta("PROFILE", pid, !!s.profile.primary);
    if (given || family) p.names = [{ metadata: meta, displayName: [given, family].filter(Boolean).join(" "), givenName: given, familyName: family }, ...((p.names as any[]) ?? [])];
    if (company || title) p.organizations = [{ metadata: meta, name: company, title }, ...((p.organizations as any[]) ?? [])];
  }
  if (s.addresses) p.addresses = s.addresses.map((formattedValue) => ({ formattedValue }));
  if (s.birthday) p.birthdays = [{ date: s.birthday.year ? s.birthday : { month: s.birthday.month, day: s.birthday.day } }];
  if (s.notes) p.biographies = [{ value: s.notes, contentType: "TEXT_PLAIN" }];
  p.memberships = ["contactGroups/myContacts", ...(s.groups ?? [])].map((contactGroupResourceName) => ({ contactGroupMembership: { contactGroupResourceName } }));
  return p;
}

/** A Tasks API task list as the fake stores it. The first list of an account is its default list. */
export interface FakeTaskList {
  id: string;
  title: string;
  updated: string;
}

/** A Tasks API task as the fake stores it. Build one with taskFixture(). */
export interface FakeTask {
  id: string;
  title: string;
  status: "needsAction" | "completed";
  updated: string;
  // Midnight UTC of the due date, as Google returns it.
  due?: string;
  notes?: string;
  parent?: string;
  completed?: string;
  // Google hides tasks completed in its own apps from a list unless showHidden is set.
  hidden?: boolean;
  // Google keeps a deleted task: reading it by id still answers, marked deleted, and lists leave it out.
  deleted?: boolean;
  links?: { type: string; description?: string; link: string }[];
}

export interface TaskSpec {
  id: string;
  title: string;
  // YYYY-MM-DD.
  due?: string;
  notes?: string;
  done?: boolean;
  parent?: string;
  hidden?: boolean;
  link?: string;
}

export function taskFixture(s: TaskSpec): FakeTask {
  const t: FakeTask = { id: s.id, title: s.title, status: s.done ? "completed" : "needsAction", updated: "2026-11-20T01:02:03.000Z" };
  if (s.due) t.due = `${s.due}T00:00:00.000Z`;
  if (s.notes) t.notes = s.notes;
  if (s.parent) t.parent = s.parent;
  if (s.done) t.completed = "2026-11-21T00:00:00.000Z";
  if (s.hidden) t.hidden = true;
  if (s.link) t.links = [{ type: "email", description: "Related email", link: s.link }];
  return t;
}

// Fields the People API returns for an Other contact.
const OTHER_FIELDS = ["names", "emailAddresses", "phoneNumbers"];

export const fake = {
  // Calendars of each mailbox, found through the address in the access token like mailboxes. "primary" is the calendar with primary set.
  calendars: {} as Record<string, FakeCalendar[]>,
  calendarDown: new Set<string>(),
  // Calendars per calendarList page, so a test can make the list span pages.
  calendarPageSize: 250,
  // Events Google looks at per page. Its pages can hold fewer matches than maxResults, or none, while more follow.
  eventScanSize: Infinity,
  eventSeq: 0,
  // Drive files by mailbox address. Tests fill it; the Drive handlers read and change it.
  drive: {} as Record<string, DriveSpec[]>,
  driveSeq: 0,
  driveIncompleteSearch: false,
  driveDown: new Set<string>(),
  // Drive requests whose path and query contain one of these get a single 401; the entry is then removed.
  driveUnauthorizedOnce: new Set<string>(),
  invalidGrant: new Set<string>(),
  gmailDown: new Set<string>(),
  mailboxes: {} as Record<string, ReturnType<typeof gmailMessage>[][]>,
  codes: {} as Record<string, { sub: string; email: string; scope: string; refresh?: string; emailVerified?: boolean; hd?: string }>,
  // kind "token" marks a refresh-token request to the OAuth endpoint; everything else is a Gmail call.
  // kind "people" marks a People API call (path starts with the part after /v1/).
  calls: [] as { method: string; path: string; body: unknown; auth: string; kind: "gmail" | "token" | "people" | "calendar" | "drive" | "tasks" }[],
  // People API state per mailbox address: saved contacts, Other contacts and contact groups.
  contacts: {} as Record<string, FakePerson[]>,
  otherContacts: {} as Record<string, FakePerson[]>,
  contactGroups: {} as Record<string, { resourceName: string; name: string; groupType?: string }[]>,
  // Mailboxes whose token lacks the other-contacts scope: otherContacts calls answer 403.
  otherContactsDenied: new Set<string>(),
  // Mailboxes whose Google project has the People API switched off: every People call answers 403 accessNotConfigured.
  peopleApiDisabled: new Set<string>(),
  // Number of upcoming updateContact calls to answer with a stale-etag refusal, after changing the stored etag as another writer would.
  staleUpdates: 0,
  // Searches return nothing for a mailbox until an empty-query warm-up request has been sent, as Google's cache does.
  warmed: new Set<string>(),
  // Tasks API state per mailbox address. An account with no lists gets one default list, "tl-default", when first used.
  taskLists: {} as Record<string, FakeTaskList[]>,
  // Tasks per mailbox address, then per list id.
  tasks: {} as Record<string, Record<string, FakeTask[]>>,
  // Mailboxes whose token lacks the tasks permission: every Tasks call answers 403 insufficientPermissions.
  tasksDenied: new Set<string>(),
  // Mailboxes whose Google project has the Tasks API switched off: every Tasks call answers 403 accessNotConfigured.
  tasksApiDisabled: new Set<string>(),
  unauthorized: new Set<string>(),
  revoked: [] as string[],
  attachmentSize: 1200,
  // Headers of every stored draft.
  draftHeaders: [] as { name: string; value: string }[],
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
    this.driveDown.clear();
    this.driveUnauthorizedOnce.clear();
    this.drive = {};
    this.driveSeq = 0;
    this.driveIncompleteSearch = false;
    this.unauthorized.clear();
    this.mailboxes = {};
    this.calendars = {};
    this.calendarDown.clear();
    this.calendarPageSize = 250;
    this.eventScanSize = Infinity;
    this.eventSeq = 0;
    this.codes = {};
    this.calls = [];
    this.contacts = {};
    this.otherContacts = {};
    this.contactGroups = {};
    this.otherContactsDenied.clear();
    this.peopleApiDisabled.clear();
    this.staleUpdates = 0;
    this.warmed.clear();
    this.taskLists = {};
    this.tasks = {};
    this.tasksDenied.clear();
    this.tasksApiDisabled.clear();
    this.revoked = [];
    this.attachmentSize = 1200;
    this.draftHeaders = [{ name: "To", value: "bob@example.test" }, { name: "Subject", value: "Re: Hello" }, { name: "In-Reply-To", value: "<orig@example.test>" }, { name: "References", value: "<orig@example.test>" }];
    this.draftBody = { mimeType: "text/plain", body: { data: enc("draft text"), size: 10 } };
  },
};

export const idToken = (claims: Record<string, unknown>) =>
  `${enc(JSON.stringify({ alg: "none" }))}.${enc(JSON.stringify({ iss: "https://accounts.google.com", aud: fake.clientId, exp: Math.floor(Date.now() / 1000) + 3600, email_verified: true, ...claims }))}.sig`;

const mailboxFor = (req: Request) => {
  const auth = req.headers.get("authorization") ?? "";
  return { auth, email: auth.replace("Bearer at-rt-", "") };
};


const PERSON_MASK_FIELDS = new Set([
  "addresses", "ageRanges", "biographies", "birthdays", "calendarUrls", "clientData", "coverPhotos", "emailAddresses", "events", "externalIds", "genders", "imClients",
  "interests", "locales", "locations", "memberships", "metadata", "miscKeywords", "names", "nicknames", "occupations", "organizations", "phoneNumbers", "photos", "relations",
  "sipAddresses", "skills", "urls", "userDefined",
]);
// The fields updatePersonFields may name; "metadata", photos and the read-only fields are refused.
const UPDATE_FIELDS = new Set([
  "addresses", "biographies", "birthdays", "calendarUrls", "clientData", "emailAddresses", "events", "externalIds", "genders", "imClients", "interests", "locales",
  "locations", "memberships", "miscKeywords", "names", "nicknames", "occupations", "organizations", "phoneNumbers", "relations", "sipAddresses", "urls", "userDefined",
]);

const apiError = (status: number, message: string, apiStatus: string, reason?: string) =>
  HttpResponse.json({ error: { code: status, message, status: apiStatus, ...(reason ? { errors: [{ reason, message }] } : {}) } }, { status });

// Keeps resourceName and etag, as Google does, plus the fields named in the mask.
function project(p: FakePerson, mask: string[]) {
  const out: Record<string, unknown> = { resourceName: p.resourceName, etag: p.etag };
  for (const f of mask) if (f in p) out[f] = p[f];
  return out;
}

const parseMask = (v: string | null): string[] | null => {
  const fields = (v ?? "").split(",").map((f) => f.trim()).filter(Boolean);
  return fields.length && fields.every((f) => PERSON_MASK_FIELDS.has(f)) ? fields : null;
};

// A Google-like prefix match: every word of the query starts one of the contact's words, email addresses, numbers or organisation words.
function matches(p: FakePerson, query: string): boolean {
  const words: string[] = [];
  const add = (v: unknown) => typeof v === "string" && words.push(...v.toLowerCase().split(/\s+/).filter(Boolean));
  for (const n of (p.names as any[]) ?? []) [n.displayName, n.givenName, n.familyName].forEach(add);
  for (const e of (p.emailAddresses as any[]) ?? []) {
    add(e.value);
    add(String(e.value ?? "").split("@")[0]);
  }
  for (const t of (p.phoneNumbers as any[]) ?? []) {
    add(t.value);
    add(String(t.value ?? "").replace(/\D/g, ""));
  }
  for (const o of (p.organizations as any[]) ?? []) [o.name, o.title].forEach(add);
  return query.toLowerCase().split(/\s+/).filter(Boolean).every((q) => words.some((w) => w.startsWith(q)));
}

// People API input names carry unstructuredName or givenName/familyName; stored names carry displayName as Google returns it.
const storeNames = (names: any[]) =>
  names.map(({ unstructuredName, metadata: _m, displayName: _d, ...parts }, i) => ({
    metadata: { primary: i === 0 },
    displayName: unstructuredName ?? [parts.givenName, parts.familyName].filter(Boolean).join(" "),
    ...Object.fromEntries(Object.entries(parts).filter(([, v]) => v)),
  }));

// Names and organisations sent for a contact become its own entries (source CONTACT). Entries from a linked profile cannot be written
// through the contact, so they stay as they were. One entry per field is primary: a primary profile entry stays so, else the first own one.
const MERGED_FIELDS = ["names", "organizations"];
function storeOwn(p: FakePerson, field: string, sent: any[]) {
  const id = p.metadata.sources[0].id;
  const linked = ((p[field] as any[]) ?? []).filter((x) => x.metadata?.source && x.metadata.source.type !== "CONTACT");
  const profilePrimary = linked.some((x) => x.metadata.primary);
  const own = (field === "names" ? storeNames(sent) : sent.map(({ metadata: _m, ...x }) => x)).map((x, i) => ({ ...x, metadata: fieldMeta("CONTACT", id, i === 0 && !profilePrimary) }));
  if (own.length || linked.length) p[field] = [...own, ...linked];
  else delete p[field];
}

const bumpEtag = (p: FakePerson) => {
  const n = Number(/-(\d+)$/.exec(p.etag)?.[1] ?? 1) + 1;
  p.etag = p.etag.replace(/-\d+$/, `-${n}`);
  for (const s of p.metadata.sources) {
    s.etag = p.etag;
    s.updateTime = "2026-12-01T00:00:00.000Z";
  }
};

let personCounter = 100;
let taskCounter = 100;

// The Tasks API keeps a due date as midnight UTC and drops any time of day.
const asTaskDue = (v: unknown): string | null => (typeof v === "string" && /^\d{4}-\d{2}-\d{2}T/.test(v) ? `${v.slice(0, 10)}T00:00:00.000Z` : null);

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
      id_token: idToken({ sub: c.sub, email: c.email, email_verified: c.emailVerified ?? true, hd: c.hd }),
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
      const offset = Number(url.searchParams.get("pageToken") ?? 0);
      const scanned = [...cal.events].sort((a, b) => when(a.start) - when(b.start)).slice(offset, offset + fake.eventScanSize);
      const items = scanned
        .filter((e) => e.status !== "cancelled" && when(e.end) > min && when(e.start) < max)
        .filter((e) => !q || [e.summary, e.description, e.location].some((v) => v?.toLowerCase().includes(q)))
        .slice(0, maxResults);
      const next = offset + fake.eventScanSize;
      return HttpResponse.json({ kind: "calendar#events", timeZone: cal.timeZone, items, ...(next < cal.events.length ? { nextPageToken: String(next) } : {}) });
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
  http.all(/^https:\/\/(?:www\.googleapis\.com|gapi\.test)\/(?:upload\/)?drive\/v3\/(.*)$/, async ({ request }) => {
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
    const allDrives = url.searchParams.get("supportsAllDrives") === "true";
    // Without supportsAllDrives Drive answers as if a shared drive item were not there. files.export alone needs no flag.
    const hidden = (id: string) => !allDrives && !path.endsWith("/export") && files.some((x) => x.id === id && x.driveId);
    const addressed = /^files\/([^/]+)/.exec(path)?.[1];
    if (addressed && hidden(addressed)) return notFound(addressed);
    const create = (spec: Omit<DriveSpec, "id">) => {
      const parent = spec.parents?.find(hidden);
      if (parent) return undefined;
      const driveId = files.find((x) => spec.parents?.includes(x.id))?.driveId;
      const f: DriveSpec = { id: `new-${++fake.driveSeq}`, ...spec, ...(driveId ? { driveId } : {}) };
      files.push(f);
      return f;
    };

    if (path === "files" && request.method === "GET") {
      const q = url.searchParams.get("q") ?? "";
      const lit = String.raw`'((?:\\.|[^'\\])*)'`;
      const unquote = (s: string) => s.replace(/\\(.)/g, "$1");
      const words = new RegExp(`fullText contains ${lit}`).exec(q)?.[1];
      const parent = new RegExp(`${lit} in parents`).exec(q)?.[1];
      // The default corpus holds only the shared drive files the account has opened, and this one has opened none.
      const sharedDrives = allDrives && url.searchParams.get("includeItemsFromAllDrives") === "true" && url.searchParams.get("corpora") === "allDrives";
      const hits = files.filter(
        (f) =>
          (sharedDrives || !f.driveId) &&
          !(/trashed = false/.test(q) && driveTrashed(files, f)) &&
          (parent === undefined || (f.parents ?? ["root"]).includes(unquote(parent))) &&
          (words === undefined || `${f.name}\n${f.content ?? ""}`.toLowerCase().includes(unquote(words).toLowerCase())),
      );
      const max = Number(url.searchParams.get("pageSize") ?? 100);
      const incomplete = fake.driveIncompleteSearch && url.searchParams.get("corpora") === "allDrives" && fields.includes("incompleteSearch");
      return HttpResponse.json({ files: hits.slice(0, max).map((f) => driveJson(files, f, fields)), ...(hits.length > max ? { nextPageToken: "next" } : {}), ...(incomplete ? { incompleteSearch: true } : {}) });
    }
    if (upload) {
      const u = body as ReturnType<typeof parseUpload>;
      const f = create({ name: u.metadata.name, mimeType: u.mediaType, parents: u.metadata.parents ?? ["root"], content: u.media });
      return f ? HttpResponse.json(driveJson(files, f, fields)) : notFound(u.metadata.parents![0]);
    }
    if (path === "files" && request.method === "POST") {
      const b = body as { name: string; mimeType: string; parents?: string[] };
      const f = create({ name: b.name, mimeType: b.mimeType, parents: b.parents ?? ["root"] });
      return f ? HttpResponse.json(driveJson(files, f, fields)) : notFound(b.parents![0]);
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
        if (add && hidden(add)) return notFound(add);
        if (add || remove.size) f.parents = [...(f.parents ?? []).filter((p) => !remove.has(p)), ...(add ? [add] : [])];
        return HttpResponse.json(driveJson(files, f, fields));
      }
      if (url.searchParams.get("alt") === "media") {
        if (f.mimeType.startsWith("application/vnd.google-apps.")) return HttpResponse.json({ error: { message: "Only files with binary content can be downloaded." } }, { status: 403 });
        return new HttpResponse(f.bytes ?? f.content ?? "", { headers: { "content-type": f.mimeType } });
      }
      return HttpResponse.json(driveJson(files, f, fields));
    }
    return HttpResponse.json({ error: { message: `unhandled ${path}` } }, { status: 404 });
  }),
  // The People API. Calendar's fake reaches Google through a GOOGLE_API_BASE of https://gapi.test; People answers there and on its own host.
  http.all(/^https:\/\/(?:gapi\.test|people\.googleapis\.com)\/v1\/(.*)$/, async ({ request }) => {
    const url = new URL(request.url);
    const path = decodeURIComponent(url.pathname.replace("/v1/", ""));
    const { auth, email } = mailboxFor(request as unknown as Request);
    const text = request.method === "GET" || request.method === "DELETE" ? "" : await request.text();
    const body = text ? JSON.parse(text) : undefined;
    fake.calls.push({ method: request.method, path: path + url.search, body, auth: email, kind: "people" });
    if (fake.unauthorized.has(email)) return apiError(401, "invalid credentials", "UNAUTHENTICATED");
    if (fake.peopleApiDisabled.has(email)) return apiError(403, "People API has not been used in this project before or it is disabled.", "PERMISSION_DENIED", "accessNotConfigured");
    const saved = (fake.contacts[email] ??= []);
    const other = (fake.otherContacts[email] ??= []);
    const q = url.searchParams;
    const notFound = () => apiError(404, "Requested entity was not found.", "NOT_FOUND", "notFound");
    let m: RegExpExecArray | null;

    if (path === "people:searchContacts" || path === "otherContacts:search") {
      const isOther = path.startsWith("otherContacts");
      if (isOther && fake.otherContactsDenied.has(email)) return apiError(403, "Request had insufficient authentication scopes.", "PERMISSION_DENIED", "insufficientPermissions");
      const mask = parseMask(q.get("readMask"));
      if (!mask || (isOther && !mask.every((f) => OTHER_FIELDS.includes(f) || f === "metadata"))) return apiError(400, "Invalid readMask.", "INVALID_ARGUMENT");
      const key = `${email}:${isOther ? "other" : "saved"}`;
      const query = q.get("query") ?? "";
      if (!query) {
        fake.warmed.add(key);
        return HttpResponse.json({});
      }
      if (!fake.warmed.has(key)) return HttpResponse.json({});
      const size = Math.min(30, Number(q.get("pageSize") || 10));
      const hits = (isOther ? other : saved).filter((p) => matches(p, query)).slice(0, size);
      return HttpResponse.json(hits.length ? { results: hits.map((p) => ({ person: project(p, mask) })) } : {});
    }
    if (path === "people/me/connections" && request.method === "GET") {
      const mask = parseMask(q.get("personFields"));
      if (!mask) return apiError(400, "Invalid personFields.", "INVALID_ARGUMENT");
      const size = Number(q.get("pageSize") || 100);
      const offset = Number(q.get("pageToken") || 0);
      return HttpResponse.json({
        connections: saved.slice(offset, offset + size).map((p) => project(p, mask)),
        totalPeople: saved.length,
        ...(saved.length > offset + size ? { nextPageToken: String(offset + size) } : {}),
      });
    }
    if (path === "people:createContact" && request.method === "POST") {
      const id = `c${++personCounter}`;
      const p = personFixture({ id });
      for (const [f, v] of Object.entries(body ?? {})) if (PERSON_MASK_FIELDS.has(f) && f !== "metadata") MERGED_FIELDS.includes(f) ? storeOwn(p, f, v as any[]) : (p[f] = v);
      saved.push(p);
      return HttpResponse.json(project(p, parseMask(q.get("personFields")) ?? [...PERSON_MASK_FIELDS]));
    }
    if ((m = /^otherContacts\/([^/:]+):copyOtherContactToMyContactsGroup$/.exec(path)) && request.method === "POST") {
      if (fake.otherContactsDenied.has(email)) return apiError(403, "Request had insufficient authentication scopes.", "PERMISSION_DENIED", "insufficientPermissions");
      const from = other.find((p) => p.resourceName === `otherContacts/${m![1]}`);
      if (!from) return notFound();
      const copyMask = String(body?.copyMask ?? "").split(",").filter(Boolean);
      if (!copyMask.length || !copyMask.every((f) => OTHER_FIELDS.includes(f))) return apiError(400, "copyMask is required and takes names, emailAddresses or phoneNumbers.", "INVALID_ARGUMENT");
      const p = personFixture({ id: `c${++personCounter}` });
      // The copy's names are the new contact's own.
      for (const f of copyMask) if (f in from) p[f] = MERGED_FIELDS.includes(f) ? (from[f] as any[]).map((x, i) => ({ ...x, metadata: fieldMeta("CONTACT", p.metadata.sources[0].id, i === 0) })) : from[f];
      p.memberships = [{ contactGroupMembership: { contactGroupResourceName: "contactGroups/myContacts" } }];
      other.splice(other.indexOf(from), 1);
      saved.push(p);
      return HttpResponse.json(project(p, [...PERSON_MASK_FIELDS]));
    }
    if ((m = /^people\/([^/:]+):updateContact$/.exec(path)) && request.method === "PATCH") {
      const p = saved.find((x) => x.resourceName === `people/${m![1]}`);
      if (!p) return notFound();
      const fields = (q.get("updatePersonFields") ?? "").split(",").filter(Boolean);
      if (!fields.length || !fields.every((f) => UPDATE_FIELDS.has(f))) return apiError(400, "updatePersonFields is required and names only fields a contact can change.", "INVALID_ARGUMENT");
      const sent = body?.metadata?.sources?.[0]?.etag;
      if (!sent) return apiError(400, "person.metadata.sources.etag is required.", "INVALID_ARGUMENT");
      // A stale update: another writer changed the contact after it was read.
      if (fake.staleUpdates > 0) {
        fake.staleUpdates--;
        bumpEtag(p);
      }
      if (sent !== p.metadata.sources[0].etag) return apiError(400, "Request person.metadata.sources.etag is different than the current etag. Clients should re-fetch the person and merge the updates.", "FAILED_PRECONDITION", "failedPrecondition");
      for (const f of fields) {
        const v = body?.[f];
        if (["names", "birthdays", "biographies", "genders"].includes(f) && Array.isArray(v) && v.length > 1) return apiError(400, `More than one value for singleton field ${f}.`, "INVALID_ARGUMENT");
        if (f === "memberships" && (!Array.isArray(v) || !v.length)) return apiError(400, "memberships cannot be updated without any memberships.", "INVALID_ARGUMENT");
      }
      for (const f of fields) {
        const v = body?.[f];
        if (MERGED_FIELDS.includes(f)) storeOwn(p, f, Array.isArray(v) ? v : []);
        else if (!Array.isArray(v) || !v.length) delete p[f];
        else p[f] = v;
      }
      bumpEtag(p);
      return HttpResponse.json(project(p, parseMask(q.get("personFields")) ?? [...PERSON_MASK_FIELDS]));
    }
    if ((m = /^people\/([^/:]+):deleteContact$/.exec(path)) && request.method === "DELETE") {
      const i = saved.findIndex((x) => x.resourceName === `people/${m![1]}`);
      if (i < 0) return notFound();
      saved.splice(i, 1);
      return HttpResponse.json({});
    }
    if ((m = /^people\/([^/:]+)$/.exec(path)) && request.method === "GET") {
      const mask = parseMask(q.get("personFields"));
      if (!mask) return apiError(400, "personFields is required.", "INVALID_ARGUMENT");
      const p = saved.find((x) => x.resourceName === `people/${m![1]}`);
      return p ? HttpResponse.json(project(p, mask)) : notFound();
    }
    if (path === "contactGroups" && request.method === "GET") {
      const all = fake.contactGroups[email] ?? [{ resourceName: "contactGroups/myContacts", name: "myContacts", groupType: "SYSTEM_CONTACT_GROUP" }];
      const size = Number(q.get("pageSize") || 30);
      const offset = Number(q.get("pageToken") || 0);
      return HttpResponse.json({
        contactGroups: all.slice(offset, offset + size).map((g) => ({ ...g, formattedName: g.name })),
        totalItems: all.length,
        ...(all.length > offset + size ? { nextPageToken: String(offset + size) } : {}),
      });
    }
    return apiError(404, `unhandled ${path}`, "NOT_FOUND");
  }),
  // The Tasks API. As with People, GOOGLE_API_BASE of https://gapi.test and the real host both answer here.
  http.all(/^https:\/\/(?:gapi\.test|tasks\.googleapis\.com)\/tasks\/v1\/(.*)$/, async ({ request }) => {
    const url = new URL(request.url);
    const path = decodeURIComponent(url.pathname.replace("/tasks/v1/", ""));
    const { auth, email } = mailboxFor(request as unknown as Request);
    const text = request.method === "GET" || request.method === "DELETE" ? "" : await request.text();
    const body = text ? JSON.parse(text) : undefined;
    fake.calls.push({ method: request.method, path: path + url.search, body, auth: email, kind: "tasks" });
    if (fake.unauthorized.has(email)) return apiError(401, "invalid credentials", "UNAUTHENTICATED");
    if (fake.tasksApiDisabled.has(email)) return apiError(403, "Tasks API has not been used in this project before or it is disabled.", "PERMISSION_DENIED", "accessNotConfigured");
    if (fake.tasksDenied.has(email)) return apiError(403, "Request had insufficient authentication scopes.", "PERMISSION_DENIED", "insufficientPermissions");
    const lists = (fake.taskLists[email] ??= [{ id: "tl-default", title: "My Tasks", updated: "2026-11-01T00:00:00.000Z" }]);
    const byList = (fake.tasks[email] ??= {});
    const q = url.searchParams;
    const notFound = () => apiError(404, "Not Found", "NOT_FOUND", "notFound");
    const invalid = (message: string) => apiError(400, message, "INVALID_ARGUMENT", "invalid");
    const listOf = (id: string) => (id === "@default" ? lists[0] : lists.find((l) => l.id === id));
    const listJson = (l: FakeTaskList) => ({ kind: "tasks#taskList", id: l.id, title: l.title, updated: l.updated, selfLink: `https://www.googleapis.com/tasks/v1/users/@me/lists/${l.id}` });
    const taskJson = (listId: string, t: FakeTask) => {
      const { hidden: _h, ...rest } = t;
      return { kind: "tasks#task", ...rest, ...(t.hidden ? { hidden: true } : {}), selfLink: `https://www.googleapis.com/tasks/v1/lists/${listId}/tasks/${t.id}`, position: "00000000000000000000" };
    };
    let m: RegExpExecArray | null;

    if (path === "users/@me/lists" && request.method === "GET") {
      const size = Math.min(100, Number(q.get("maxResults") || 20));
      const offset = Number(q.get("pageToken") || 0);
      return HttpResponse.json({ kind: "tasks#taskLists", items: lists.slice(offset, offset + size).map(listJson), ...(lists.length > offset + size ? { nextPageToken: String(offset + size) } : {}) });
    }
    if (path === "users/@me/lists" && request.method === "POST") {
      if (typeof body?.title !== "string" || !body.title) return invalid("title is required.");
      const l = { id: `tl-${++taskCounter}`, title: body.title, updated: "2026-12-01T00:00:00.000Z" };
      lists.push(l);
      return HttpResponse.json(listJson(l));
    }
    if ((m = /^users\/@me\/lists\/([^/]+)$/.exec(path))) {
      const l = listOf(m[1]);
      if (!l) return notFound();
      if (request.method === "GET") return HttpResponse.json(listJson(l));
      if (request.method === "PATCH") {
        if (typeof body?.title !== "string" || !body.title) return invalid("title is required.");
        l.title = body.title;
        l.updated = "2026-12-01T00:00:00.000Z";
        return HttpResponse.json(listJson(l));
      }
      if (request.method === "DELETE") {
        if (l === lists[0]) return invalid("The default task list cannot be deleted.");
        lists.splice(lists.indexOf(l), 1);
        delete byList[l.id];
        return HttpResponse.json({});
      }
    }
    if ((m = /^lists\/([^/]+)\/tasks$/.exec(path))) {
      const l = listOf(m[1]);
      if (!l) return notFound();
      const tasks = (byList[l.id] ??= []);
      if (request.method === "GET") {
        const showCompleted = q.get("showCompleted") !== "false";
        const showHidden = q.get("showHidden") === "true";
        const dueMin = q.get("dueMin");
        const dueMax = q.get("dueMax");
        for (const bound of [dueMin, dueMax]) if (bound && Number.isNaN(Date.parse(bound))) return invalid("Invalid due bound.");
        const size = Math.min(100, Number(q.get("maxResults") || 20));
        const offset = Number(q.get("pageToken") || 0);
        const hits = tasks.filter((t) => {
          if (t.deleted && q.get("showDeleted") !== "true") return false;
          if (t.status === "completed" && (!showCompleted || (t.hidden && !showHidden))) return false;
          // Both bounds are inclusive here, and a task with no due date never passes a bound.
          if (dueMin && !(t.due && Date.parse(t.due) >= Date.parse(dueMin))) return false;
          if (dueMax && !(t.due && Date.parse(t.due) <= Date.parse(dueMax))) return false;
          return true;
        });
        return HttpResponse.json({ kind: "tasks#tasks", items: hits.slice(offset, offset + size).map((t) => taskJson(l.id, t)), ...(hits.length > offset + size ? { nextPageToken: String(offset + size) } : {}) });
      }
      if (request.method === "POST") {
        if (typeof body?.title !== "string" || !body.title) return invalid("title is required.");
        const parent = q.get("parent");
        if (parent && !tasks.some((t) => t.id === parent)) return invalid("Invalid parent task.");
        const t = taskFixture({ id: `t${++taskCounter}`, title: body.title });
        t.updated = "2026-12-01T00:00:00.000Z";
        if (body.notes) t.notes = String(body.notes);
        if (body.due !== undefined) {
          const due = asTaskDue(body.due);
          if (!due) return invalid("Invalid due date.");
          t.due = due;
        }
        if (parent) t.parent = parent;
        tasks.push(t);
        return HttpResponse.json(taskJson(l.id, t));
      }
    }
    if ((m = /^lists\/([^/]+)\/tasks\/([^/]+)$/.exec(path))) {
      const l = listOf(m[1]);
      const tasks = l ? (byList[l.id] ?? []) : [];
      const t = tasks.find((x) => x.id === m![2]);
      if (!l || !t) return notFound();
      if (request.method === "GET") return HttpResponse.json(taskJson(l.id, t));
      if (request.method === "DELETE") {
        // Google removes a task's subtasks with it.
        for (const x of tasks) if (x.id === t.id || x.parent === t.id) x.deleted = true;
        return HttpResponse.json({});
      }
      if (request.method === "PATCH") {
        const sent = (body ?? {}) as Record<string, unknown>;
        for (const [f, v] of Object.entries(sent)) {
          if (!["title", "notes", "due", "status", "completed"].includes(f)) return invalid(`Cannot change ${f}.`);
          if (v === null) {
            if (f === "title" || f === "status") return invalid(`${f} cannot be cleared.`);
            delete (t as any)[f];
          } else if (f === "due") {
            const due = asTaskDue(v);
            if (!due) return invalid("Invalid due date.");
            t.due = due;
          } else if (f === "status") {
            if (v !== "needsAction" && v !== "completed") return invalid("Invalid status.");
            t.status = v;
            if (v === "completed") t.completed = "2026-12-01T00:00:00.000Z";
          } else if (f === "completed") {
            t.completed = String(v);
          } else {
            (t as any)[f] = String(v);
          }
        }
        // Google drops the completion date of a task that is open again.
        if (t.status === "needsAction") delete t.completed;
        t.updated = "2026-12-01T00:00:00.000Z";
        return HttpResponse.json(taskJson(l.id, t));
      }
    }
    return apiError(404, `unhandled ${path}`, "NOT_FOUND");
  }),
  http.post(/^https:\/\/(?:gmail\.test|gmail\.googleapis\.com)\/batch\/gmail\/v1$/, async ({ request }) => {
    const { email } = mailboxFor(request as unknown as Request);
    const body = new TextDecoder().decode(await request.arrayBuffer());
    fake.calls.push({ method: "POST", path: "batch/gmail/v1", body, auth: email, kind: "gmail" });
    if (fake.unauthorized.has(email)) return HttpResponse.json({ error: { message: "invalid credentials" } }, { status: 401 });
    if (fake.gmailDown.has(email)) return HttpResponse.json({ error: { message: "backend error" } }, { status: 500 });
    const boundary = /boundary=([^;\s]+)/.exec(request.headers.get("content-type") ?? "")?.[1];
    if (!boundary) return new HttpResponse("bad boundary", { status: 400 });
    const parts = body.split(`--${boundary}`).slice(1, -1);
    const replies = parts.map((part, i) => {
      const requestLine = /^\r\nContent-Type: application\/http\r\nContent-ID: <(\d+)>\r\n\r\nGET (\/gmail\/v1\/users\/me\/threads\/[^\s?]+\?[^\s]+) HTTP\/1\.1\r\n\r\n\r\n$/.exec(part);
      if (!requestLine || requestLine[1] !== String(i)) throw new Error("Invalid batch request");
      const inner = new URL(requestLine[2], "https://gmail.test");
      if (inner.searchParams.get("format") !== "metadata" || inner.searchParams.get("fields") !== "messages(id,labelIds,snippet,payload(headers(name,value)))" || inner.searchParams.getAll("metadataHeaders").join(",") !== "Subject,From,Date") throw new Error("Invalid batch fields");
      const id = decodeURIComponent(inner.pathname.split("/").at(-1)!);
      const thread = (fake.mailboxes[email] ?? []).find((t) => t[0].threadId === id);
      const status = thread ? 200 : 404;
      const data = thread ? { id, messages: thread } : { error: { message: "not found" } };
      return `--fake_batch\r\nContent-Type: application/http\r\nContent-ID: <response-${i}>\r\n\r\nHTTP/1.1 ${status} ${thread ? "OK" : "Not Found"}\r\nContent-Type: application/json\r\n\r\n${JSON.stringify(data)}\r\n`;
    });
    return new HttpResponse(`${replies.join("")}--fake_batch--\r\n`, { headers: { "content-type": "multipart/mixed; boundary=fake_batch" } });
  }),
  http.all(/^https:\/\/(?:gmail\.test|gmail\.googleapis\.com)\/gmail\/v1\/users\/me\/(.*)$/, async ({ request }) => {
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
      let hit = threads.flat().find((x) => x.id === m![1]);
      // Like the attachment endpoint above, a mailbox a test never filled holds any message, with attachment att1.
      if (!hit && !fake.mailboxes[email]) {
        hit = gmailMessage({ id: m[1], threadId: "t1", from: "bob@example.test", to: email, subject: "Invoice", body: "Attached", messageId: `<${m[1]}@example.test>` });
        hit.payload.parts[1].body.size = fake.attachmentSize;
      }
      return hit ? HttpResponse.json(hit) : HttpResponse.json({ error: { message: "not found" } }, { status: 404 });
    }
    // Gmail lists its built in labels too, with the id as the name.
    if (path === "labels") return HttpResponse.json({ labels: [{ id: "Label_7", name: "Clients", type: "user" }, ...["INBOX", "UNREAD", "STARRED", "IMPORTANT", "SPAM", "TRASH", "SENT", "DRAFT"].map((id) => ({ id, name: id, type: "system" }))] });
    if (/^threads\/[^/]+\/(modify|trash|untrash)$/.test(path)) return HttpResponse.json({ id: "t1" });
    if (path === "drafts" && request.method === "POST") return HttpResponse.json({ id: "d1", message: { id: "m-d1", threadId: body?.message?.threadId ?? "t-new" } });
    if (path === "drafts/send") return HttpResponse.json({ id: "sent1", threadId: "t1" });
    if ((m = /^drafts\/([^/]+)$/.exec(path))) {
      if (request.method === "PUT") return HttpResponse.json({ id: m[1], message: { id: "m-d1", threadId: body?.message?.threadId } });
      if (request.method === "DELETE") return HttpResponse.json({});
      // format=metadata gives the headers only; the parts come with format=full.
      const tree = url.searchParams.get("format") === "metadata" ? {} : fake.draftBody;
      return HttpResponse.json({ id: m[1], message: { id: "m-d1", threadId: "t1", payload: { headers: fake.draftHeaders, ...tree } } });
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
export async function fakeResponse(req: Request) {
  const res = await getResponse(handlers, req);
  if (!res) throw new Error(`Unmocked request: ${req.method} ${req.url}`);
  return res;
}
export function installFake() {
  if (installed) return;
  installed = true;
  globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const req = new Request(input, init);
    return fakeResponse(req);
  };
}

export function rawOf(call: { body: any }): string {
  const raw = call.body.message.raw as string;
  const bin = atob(raw.replace(/-/g, "+").replace(/_/g, "/"));
  return decodeURIComponent(escape(bin));
}
