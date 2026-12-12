// Fake Google for tests: Google's sign-in and token endpoints, the Gmail API, the People API and the Tasks API, answered by msw handlers with no network.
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
}

/** A saved contact (people/<id>) or, with kind "other", an Other contact (otherContacts/<id>). */
export function personFixture(s: PersonSpec): FakePerson {
  const other = s.kind === "other";
  const etag = `etag-${s.id}-1`;
  const p: FakePerson = {
    resourceName: `${other ? "otherContacts" : "people"}/${s.id}`,
    etag,
    metadata: { sources: [{ type: other ? "OTHER_CONTACT" : "CONTACT", id: s.id, etag, updateTime: "2026-11-20T01:02:03.000Z" }] },
  };
  if (s.name || s.given || s.family) p.names = [{ metadata: { primary: true }, displayName: s.name ?? [s.given, s.family].filter(Boolean).join(" "), givenName: s.given, familyName: s.family }];
  if (s.emails) p.emailAddresses = s.emails.map((value) => ({ value }));
  if (s.phones) p.phoneNumbers = s.phones.map((x) => ({ value: x.value, type: x.type ?? "other" }));
  if (other) return p;
  if (s.company || s.title) p.organizations = [{ name: s.company, title: s.title }];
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
  invalidGrant: new Set<string>(),
  gmailDown: new Set<string>(),
  mailboxes: {} as Record<string, ReturnType<typeof gmailMessage>[][]>,
  codes: {} as Record<string, { sub: string; email: string; scope: string; refresh?: string; emailVerified?: boolean }>,
  // kind "token" marks a refresh-token request to the OAuth endpoint; everything else is a Gmail call.
  // kind "people" marks a People API call (path starts with the part after /v1/).
  // kind "tasks" marks a Tasks API call (path starts with the part after /tasks/v1/).
  calls: [] as { method: string; path: string; body: unknown; auth: string; kind: "gmail" | "token" | "people" | "tasks" }[],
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
      id_token: idToken({ sub: c.sub, email: c.email, email_verified: c.emailVerified ?? true }),
    });
  }),
  http.post("https://oauth.test/revoke", async ({ request }) => {
    if (fake.revokeFails) return HttpResponse.json({ error: "server_error" }, { status: 500 });
    fake.revoked.push(String((await request.formData()).get("token") ?? ""));
    return HttpResponse.json({});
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
      for (const [f, v] of Object.entries(body ?? {})) if (PERSON_MASK_FIELDS.has(f) && f !== "metadata") p[f] = f === "names" ? storeNames(v as any[]) : v;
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
      for (const f of copyMask) if (f in from) p[f] = from[f];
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
        if (!Array.isArray(v) || !v.length) delete p[f];
        else p[f] = f === "names" ? storeNames(v) : v;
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
        byList[l.id] = tasks.filter((x) => x.id !== t.id && x.parent !== t.id);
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
