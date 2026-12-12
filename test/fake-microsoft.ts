// Fake Microsoft for tests, registered with useHandlers() from fake-google.ts so one fetch replacement serves both.
// State lives on `msFake`: call msFake.reset() between tests and read msFake.calls to see what the server sent. All values are fake.
import { HttpResponse, http } from "msw";
import { useHandlers } from "./fake-google";

// Fake Entra token endpoint and Microsoft Graph mail API. Hosts match vitest.config.ts.
export const MS_CLIENT_ID = "11111111-2222-3333-4444-555555555555";
export const MS_CLIENT_SECRET = "fake-entra-secret-value";

type Addr = { emailAddress: { name?: string; address: string } };
export type FakeMsg = {
  id: string;
  conversationId: string;
  subject: string;
  from?: Addr;
  toRecipients?: Addr[];
  ccRecipients?: Addr[];
  receivedDateTime: string;
  internetMessageId?: string;
  body: { contentType: string; content: string };
  bodyPreview: string;
  isRead: boolean;
  isDraft: boolean;
  flag: { flagStatus: string };
  categories: string[];
  parentFolderId: string;
  hasAttachments: boolean;
};

type FakeAddress = { street?: string; city?: string; state?: string; countryOrRegion?: string; postalCode?: string };
export type FakeContact = {
  id: string;
  displayName?: string;
  givenName?: string;
  surname?: string;
  emailAddresses?: { name?: string; address: string }[];
  mobilePhone?: string | null;
  homePhones?: string[];
  businessPhones?: string[];
  companyName?: string;
  jobTitle?: string;
  homeAddress?: FakeAddress;
  businessAddress?: FakeAddress;
  otherAddress?: FakeAddress;
  birthday?: string | null;
  personalNotes?: string;
  parentFolderId: string;
  lastModifiedDateTime: string;
};
// A /me/people entry. `subclass` is personType.subclass: ImplicitContact is a person from mail, PersonalContact a saved contact.
export type FakePerson = {
  id: string;
  displayName: string;
  scoredEmailAddresses: { address: string; relevanceScore: number }[];
  subclass: "ImplicitContact" | "PersonalContact" | "OrganizationUser";
  phones?: { type: string; number: string }[];
  companyName?: string;
  jobTitle?: string;
};

// To Do. A task keeps its `listId` here only; it is left out of every answer, as Graph does.
export type FakeTodoList = { id: string; displayName: string; wellknownListName: "none" | "defaultList" | "flaggedEmails" };
type FakeDateTime = { dateTime: string; timeZone: string } | null;
export type FakeTodoTask = {
  id: string;
  listId: string;
  title: string;
  body?: { content: string; contentType: string };
  status: "notStarted" | "inProgress" | "completed" | "waitingOnOthers" | "deferred";
  importance: "low" | "normal" | "high";
  isReminderOn: boolean;
  dueDateTime?: FakeDateTime;
  reminderDateTime?: FakeDateTime;
  completedDateTime?: FakeDateTime;
  recurrence?: unknown;
  // Only sent when the request asks for $expand=linkedResources.
  linkedResources?: { id: string; webUrl?: string; applicationName?: string; displayName?: string; externalId?: string }[];
  lastModifiedDateTime: string;
};

export const CONTACT_FOLDER = "cf-contacts";
export const TODO_DEFAULT_LIST = "tl-default";

export const FOLDER_IDS: Record<string, string> = {
  inbox: "f-inbox",
  archive: "f-archive",
  junkemail: "f-junk",
  deleteditems: "f-deleted",
  sentitems: "f-sent",
  drafts: "f-drafts",
};

const addr = (s: string): Addr => {
  const m = /^(.*?)\s*<([^<>]+)>$/.exec(s);
  return m ? { emailAddress: { name: m[1], address: m[2] } } : { emailAddress: { address: s } };
};

export function msMessage(m: { id: string; conv: string; from: string; to: string; cc?: string; subject: string; body: string; folder?: string; isRead?: boolean; isDraft?: boolean; date?: string; categories?: string[]; attachments?: boolean }): FakeMsg {
  return {
    id: m.id,
    conversationId: m.conv,
    subject: m.subject,
    from: addr(m.from),
    toRecipients: m.to.split(",").map((x) => addr(x.trim())),
    ccRecipients: m.cc ? m.cc.split(",").map((x) => addr(x.trim())) : [],
    receivedDateTime: m.date ?? "2026-11-23T09:00:00Z",
    internetMessageId: `<${m.id}@example.test>`,
    body: { contentType: "text", content: m.body },
    bodyPreview: m.body.slice(0, 40),
    isRead: m.isRead ?? false,
    isDraft: m.isDraft ?? false,
    flag: { flagStatus: "notFlagged" },
    categories: m.categories ?? [],
    parentFolderId: FOLDER_IDS[m.folder ?? "inbox"],
    hasAttachments: m.attachments ?? false,
  };
}

export const msFake = {
  // code -> who signs in and what they grant.
  codes: {} as Record<string, { id: string; email: string; scope: string; refresh?: string; mailNull?: boolean }>,
  users: {} as Record<string, { id: string; mail: string | null; userPrincipalName: string }>,
  mailboxes: {} as Record<string, FakeMsg[]>,
  categories: ["Clients"],
  invalidGrant: new Set<string>(),
  unauthorized: new Set<string>(),
  // Accounts that sign in but have no Exchange mailbox, as a user without a mail licence.
  noMailbox: new Set<string>(),
  // Profile photos: "sized" answers photos/96x96, "plain" only photo/$value, as personal accounts do.
  photos: {} as Record<string, "sized" | "plain">,
  // When true, every refresh hands back a new refresh token, as Entra does.
  rotate: false,
  calls: [] as { method: string; path: string; query: Record<string, string>; body: any; mailbox: string; kind: "graph" | "token" | "batch"; prefer?: string }[],
  // Paths to answer once with 429 and Retry-After: 0.
  throttleOnce: new Set<string>(),
  // Paths to answer once with 503.
  unavailableOnce: new Set<string>(),
  attachmentSize: 16,
  // Contacts and ranked people per mailbox. contactFolders are shared by every mailbox.
  contacts: {} as Record<string, FakeContact[]>,
  contactFolders: [{ id: CONTACT_FOLDER, displayName: "Contacts" }] as { id: string; displayName: string }[],
  people: {} as Record<string, FakePerson[]>,
  // Mailboxes whose token lacks People.Read: /me/people answers 403.
  peopleDenied: new Set<string>(),
  contactSeq: 0,
  // To Do lists and tasks per mailbox. A mailbox with no entry has the default list "Tasks" (TODO_DEFAULT_LIST) and no tasks.
  todoLists: {} as Record<string, FakeTodoList[]>,
  todoTasks: {} as Record<string, FakeTodoTask[]>,
  // Time zone per mailbox for /me/mailboxSettings/timeZone; "UTC" when not set. A mailbox in `settingsDenied` answers 403.
  timeZones: {} as Record<string, string>,
  settingsDenied: new Set<string>(),
  todoSeq: 0,
  tokenForms: [] as Record<string, string>[],
  drafts: 0,
  reset() {
    this.codes = {};
    this.users = {};
    this.mailboxes = {};
    this.categories = ["Clients"];
    this.invalidGrant.clear();
    this.unauthorized.clear();
    this.noMailbox.clear();
    this.photos = {};
    this.rotate = false;
    this.calls = [];
    this.tokenForms = [];
    this.drafts = 0;
    this.throttleOnce.clear();
    this.unavailableOnce.clear();
    this.attachmentSize = 16;
    this.contacts = {};
    this.contactFolders = [{ id: CONTACT_FOLDER, displayName: "Contacts" }];
    this.people = {};
    this.peopleDenied.clear();
    this.contactSeq = 0;
    this.todoLists = {};
    this.todoTasks = {};
    this.timeZones = {};
    this.settingsDenied.clear();
    this.todoSeq = 0;
  },
};

// Access tokens are "msat-" + the refresh token; refresh tokens are "msrt-<email>" plus "~n" after rotation.
const mailboxOf = (req: Request) => (req.headers.get("authorization") ?? "").replace("Bearer msat-msrt-", "").replace(/~\d+$/, "");

const err = (status: number, message: string) => HttpResponse.json({ error: { code: "x", message } }, { status });
const folderId = (name: string) => FOLDER_IDS[name] ?? name;

function list(box: FakeMsg[], url: URL, folder?: string) {
  let out = folder ? box.filter((m) => m.parentFolderId === folderId(folder)) : [...box];
  const filter = url.searchParams.get("$filter") ?? "";
  const conv = /conversationId eq '([^']+)'/.exec(filter);
  if (conv) out = out.filter((m) => m.conversationId === conv[1]);
  const since = /receivedDateTime ge (\S+)/.exec(filter);
  if (since) out = out.filter((m) => m.receivedDateTime >= since[1]);
  const read = /isRead eq (true|false)/.exec(filter);
  if (read) out = out.filter((m) => m.isRead === (read[1] === "true"));
  const search = url.searchParams.get("$search");
  if (search) {
    const text = search.replace(/^"|"$/g, "").toLowerCase();
    if (!text.includes(":")) out = out.filter((m) => `${m.subject} ${m.body.content}`.toLowerCase().includes(text));
    // Real Graph left Deleted Items out of a mailbox-wide $search (seen 9 Dec 2026).
    if (!folder) out = out.filter((m) => m.parentFolderId !== FOLDER_IDS.deleteditems);
  }
  const order = url.searchParams.get("$orderby");
  if (order) out.sort((a, b) => (order.endsWith(" asc") ? a.receivedDateTime.localeCompare(b.receivedDateTime) : b.receivedDateTime.localeCompare(a.receivedDateTime)));
  const top = Number(url.searchParams.get("$top") ?? 10);
  const skip = Number(url.searchParams.get("$skip") ?? 0);
  out = out.slice(skip);
  return HttpResponse.json({ value: out.slice(0, top), ...(out.length > top ? { "@odata.nextLink": "https://graph.test/v1.0/next" } : {}) });
}

const unquote = (s: string) => s.replace(/''/g, "'");

// Pages a list as Graph does: $top items from $skip, with a nextLink while more remain.
function page<T>(items: T[], url: URL) {
  const top = Number(url.searchParams.get("$top") ?? 10);
  const skip = Number(url.searchParams.get("$skip") ?? 0);
  const rest = items.slice(skip);
  return HttpResponse.json({ value: rest.slice(0, top), ...(rest.length > top ? { "@odata.nextLink": "https://graph.test/v1.0/next" } : {}) });
}

// Graph holds at most two home and two business numbers per contact.
const badPhones = (b: Partial<FakeContact>) => (b.homePhones?.length ?? 0) > 2 || (b.businessPhones?.length ?? 0) > 2;

// /me/contacts, /me/contactFolders and /me/people. Returns undefined for any other path.
function contactsRoute(request: Request, url: URL, path: string, mailbox: string, body: any) {
  let m: RegExpExecArray | null;
  const all = (msFake.contacts[mailbox] ??= []);
  const create = (folder: string) => {
    if (badPhones(body)) return err(400, "Too many phone numbers");
    const c: FakeContact = { id: `ct-${++msFake.contactSeq}`, ...body, parentFolderId: folder, lastModifiedDateTime: "2026-11-24T00:00:00Z" };
    all.push(c);
    return HttpResponse.json(c, { status: 201 });
  };
  if (path === "contactFolders" && request.method === "GET") return HttpResponse.json({ value: msFake.contactFolders });
  if ((m = /^contactFolders\/([^/]+)\/contacts$/.exec(path))) {
    const folder = decodeURIComponent(m[1]);
    if (!msFake.contactFolders.some((f) => f.id === folder)) return err(404, "The specified folder could not be found in the store.");
    return request.method === "POST" ? create(folder) : page(all.filter((c) => c.parentFolderId === folder), url);
  }
  if (path === "contacts") {
    if (request.method === "POST") return create(CONTACT_FOLDER);
    let out = [...all];
    const mail = /address eq '((?:[^']|'')*)'/.exec(url.searchParams.get("$filter") ?? "");
    if (mail) out = out.filter((c) => (c.emailAddresses ?? []).some((e) => e.address.toLowerCase() === unquote(mail[1]).toLowerCase()));
    return page(out, url);
  }
  if ((m = /^contacts\/([^/]+)$/.exec(path))) {
    const c = all.find((x) => x.id === decodeURIComponent(m![1]));
    if (!c) return err(404, "The specified object was not found in the store.");
    if (request.method === "DELETE") {
      all.splice(all.indexOf(c), 1);
      return new HttpResponse(null, { status: 204 });
    }
    if (request.method === "PATCH") {
      if (badPhones(body)) return err(400, "Too many phone numbers");
      Object.assign(c, body, { lastModifiedDateTime: "2026-11-25T00:00:00Z" });
    }
    return HttpResponse.json(c);
  }
  if (path === "people") {
    if (msFake.peopleDenied.has(mailbox)) return err(403, "Access is denied. Check credentials and try again.");
    const q = (url.searchParams.get("$search") ?? "").replace(/^"|"$/g, "").toLowerCase();
    const out = (msFake.people[mailbox] ?? [])
      .filter((p) => `${p.displayName} ${p.scoredEmailAddresses.map((e) => e.address).join(" ")}`.toLowerCase().includes(q))
      .map(({ subclass, ...p }) => ({ ...p, personType: { class: "Person", subclass } }));
    return page(out, url);
  }
  return undefined;
}

// Graph writes a date-time with seven fraction digits.
const stamp = (d: { dateTime: string; timeZone: string } | null | undefined): FakeDateTime | undefined =>
  d === undefined ? undefined : d === null ? null : { ...d, dateTime: /\.\d+$/.test(d.dateTime) ? d.dateTime : `${d.dateTime}.0000000` };

// /me/todo/lists, their tasks, and /me/mailboxSettings/timeZone. Returns undefined for any other path.
function todoRoute(request: Request, url: URL, path: string, mailbox: string, body: any) {
  let m: RegExpExecArray | null;
  if (path === "mailboxSettings/timeZone") {
    if (msFake.settingsDenied.has(mailbox)) return err(403, "Access is denied.");
    return HttpResponse.json({ "@odata.context": "https://graph.test/v1.0/$metadata#Me/mailboxSettings/timeZone", value: msFake.timeZones[mailbox] ?? "UTC" });
  }
  if (!path.startsWith("todo/lists")) return undefined;
  const lists = (msFake.todoLists[mailbox] ??= [{ id: TODO_DEFAULT_LIST, displayName: "Tasks", wellknownListName: "defaultList" }]);
  const tasks = (msFake.todoTasks[mailbox] ??= []);
  const missing = () => err(404, "The specified object was not found in the store.");
  const out = (t: FakeTodoTask, expand: boolean) => {
    const { listId: _listId, linkedResources, ...rest } = t;
    return { ...rest, ...(expand ? { linkedResources: linkedResources ?? [] } : {}) };
  };
  if (path === "todo/lists") {
    if (request.method === "POST") {
      const l: FakeTodoList = { id: `tl-${++msFake.todoSeq}`, displayName: body.displayName, wellknownListName: "none" };
      lists.push(l);
      return HttpResponse.json(l, { status: 201 });
    }
    const top = Number(url.searchParams.get("$top") ?? 10);
    const skip = Number(url.searchParams.get("$skip") ?? 0);
    const next = new URL(url);
    next.searchParams.set("$skip", String(skip + top));
    return HttpResponse.json({ value: lists.slice(skip, skip + top), ...(skip + top < lists.length ? { "@odata.nextLink": next.toString() } : {}) });
  }
  if ((m = /^todo\/lists\/([^/]+)$/.exec(path))) {
    const l = lists.find((x) => x.id === decodeURIComponent(m![1]));
    if (!l) return missing();
    if (request.method === "DELETE") {
      // Graph refuses to delete the default list; Postie should not even ask.
      if (l.wellknownListName === "defaultList") return err(400, "The default list cannot be deleted.");
      lists.splice(lists.indexOf(l), 1);
      for (let i = tasks.length - 1; i >= 0; i--) if (tasks[i].listId === l.id) tasks.splice(i, 1);
      return new HttpResponse(null, { status: 204 });
    }
    if (request.method === "PATCH") Object.assign(l, { displayName: body.displayName ?? l.displayName });
    return HttpResponse.json(l);
  }
  if ((m = /^todo\/lists\/([^/]+)\/tasks$/.exec(path))) {
    const listId = decodeURIComponent(m[1]);
    if (!lists.some((x) => x.id === listId)) return missing();
    const expand = (url.searchParams.get("$expand") ?? "") === "linkedResources";
    if (request.method === "POST") {
      if (!body?.title) return err(400, "title is required");
      const t: FakeTodoTask = {
        status: "notStarted",
        importance: "normal",
        isReminderOn: false,
        ...body,
        id: `tk-${++msFake.todoSeq}`,
        listId,
        dueDateTime: stamp(body.dueDateTime),
        reminderDateTime: stamp(body.reminderDateTime),
        linkedResources: (body.linkedResources ?? []).map((r: object, i: number) => ({ id: `lr-${msFake.todoSeq}-${i}`, ...r })),
        lastModifiedDateTime: "2026-12-01T00:00:00Z",
      };
      tasks.push(t);
      return HttpResponse.json(out(t, false), { status: 201 });
    }
    const filter = url.searchParams.get("$filter") ?? "";
    let mine = tasks.filter((t) => t.listId === listId);
    if (/status eq 'completed'/.test(filter)) mine = mine.filter((t) => t.status === "completed");
    else if (/status ne 'completed'/.test(filter)) mine = mine.filter((t) => t.status !== "completed");
    const top = Number(url.searchParams.get("$top") ?? 10);
    return HttpResponse.json({ value: mine.slice(0, top).map((t) => out(t, expand)), ...(mine.length > top ? { "@odata.nextLink": "https://graph.test/v1.0/next" } : {}) });
  }
  if ((m = /^todo\/lists\/([^/]+)\/tasks\/([^/]+)$/.exec(path))) {
    const listId = decodeURIComponent(m[1]);
    if (!lists.some((x) => x.id === listId)) return missing();
    const t = tasks.find((x) => x.listId === listId && x.id === decodeURIComponent(m![2]));
    if (!t) return missing();
    if (request.method === "DELETE") {
      tasks.splice(tasks.indexOf(t), 1);
      return new HttpResponse(null, { status: 204 });
    }
    if (request.method === "PATCH") {
      const { dueDateTime, reminderDateTime, linkedResources: _l, ...rest } = body;
      Object.assign(t, rest, { lastModifiedDateTime: "2026-12-02T00:00:00Z" });
      if (dueDateTime !== undefined) t.dueDateTime = stamp(dueDateTime);
      if (reminderDateTime !== undefined) t.reminderDateTime = stamp(reminderDateTime);
      if (body.status === "completed") t.completedDateTime = { dateTime: "2026-12-02T00:00:00.0000000", timeZone: "UTC" };
      else if (body.status) t.completedDateTime = null;
    }
    return HttpResponse.json(out(t, (url.searchParams.get("$expand") ?? "") === "linkedResources"));
  }
  return undefined;
}

const handlers = [
  http.post("https://mslogin.test/common/oauth2/v2.0/token", async ({ request }) => {
    const form = Object.fromEntries((await request.formData()).entries()) as Record<string, string>;
    msFake.tokenForms.push(form);
    if (form.client_id !== MS_CLIENT_ID || form.client_secret !== MS_CLIENT_SECRET) return HttpResponse.json({ error: "invalid_client", error_description: "AADSTS7000215 trace id 123" }, { status: 401 });
    if (form.grant_type === "refresh_token") {
      const rt = form.refresh_token;
      msFake.calls.push({ method: "POST", path: "token", query: {}, body: undefined, mailbox: rt.replace("msrt-", "").replace(/~\d+$/, ""), kind: "token" });
      if (msFake.invalidGrant.has(rt)) return HttpResponse.json({ error: "invalid_grant", error_description: "AADSTS70008 expired" }, { status: 400 });
      const next = msFake.rotate ? `${rt.replace(/~\d+$/, "")}~${Number(/~(\d+)$/.exec(rt)?.[1] ?? 0) + 1}` : undefined;
      return HttpResponse.json({ access_token: `msat-${rt}`, token_type: "Bearer", expires_in: 3600, scope: "https://graph.microsoft.com/Mail.ReadWrite", ...(next ? { refresh_token: next } : {}) });
    }
    const c = msFake.codes[form.code];
    if (!c) return HttpResponse.json({ error: "invalid_grant" }, { status: 400 });
    const box = (c.refresh ?? `msrt-${c.email}`).replace("msrt-", "").replace(/~\d+$/, "");
    msFake.users[box] = { id: c.id, mail: c.mailNull ? null : c.email, userPrincipalName: c.email };
    return HttpResponse.json({ access_token: `msat-${c.refresh ?? `msrt-${c.email}`}`, token_type: "Bearer", expires_in: 3600, scope: c.scope, refresh_token: c.refresh, id_token: "unused" });
  }),
  http.post("https://graph.test/v1.0/$batch", async ({ request }) => {
    const body = (await request.json()) as { requests: { id: string; url: string }[] };
    msFake.calls.push({ method: "POST", path: "$batch", query: {}, body, mailbox: mailboxOf(request as unknown as Request), kind: "batch" });
    return HttpResponse.json({
      responses: body.requests.map((r) => {
        const name = /^\/me\/mailFolders\/([a-z]+)\?/.exec(r.url)?.[1] ?? "";
        return FOLDER_IDS[name] ? { id: r.id, status: 200, body: { id: FOLDER_IDS[name] } } : { id: r.id, status: 404, body: { error: { message: "not found" } } };
      }),
    });
  }),
  http.all(/^https:\/\/graph\.test\/v1\.0\/me(\/.*)?$/, async ({ request }) => {
    const url = new URL(request.url);
    const path = url.pathname.replace(/^\/v1\.0\/me\/?/, "");
    const mailbox = mailboxOf(request as unknown as Request);
    const text = request.method === "GET" || request.method === "DELETE" ? "" : await request.text();
    const body = text ? JSON.parse(text) : undefined;
    msFake.calls.push({ method: request.method, path, query: Object.fromEntries(url.searchParams), body, mailbox, kind: "graph", prefer: request.headers.get("prefer") ?? "" });
    if (msFake.unauthorized.has(mailbox)) return err(401, "InvalidAuthenticationToken");
    if (msFake.unavailableOnce.delete(path)) return err(503, "unavailable");
    if (msFake.throttleOnce.delete(path)) return HttpResponse.json({ error: { message: "throttled" } }, { status: 429, headers: { "retry-after": "0" } });
    if (path === "") {
      const u = msFake.users[mailbox] ?? { id: `id-${mailbox}`, mail: mailbox, userPrincipalName: mailbox };
      return HttpResponse.json(u);
    }
    if (path === "photos/96x96/$value" || path === "photo/$value") {
      const kind = msFake.photos[mailbox];
      if (!kind || (kind === "plain" && path !== "photo/$value")) return err(404, "ImageNotFound");
      return new HttpResponse(new Uint8Array([0xff, 0xd8, 0xff, 0xe0, path.length]), { headers: { "content-type": "image/jpeg" } });
    }
    if (msFake.noMailbox.has(mailbox)) return err(404, "The mailbox is either inactive, soft-deleted, or is hosted on-premise.");
    if (path === "mailFolders/inbox" && request.method === "GET") return HttpResponse.json({ id: FOLDER_IDS.inbox });
    const viaContacts = contactsRoute(request as unknown as Request, url, path, mailbox, body);
    if (viaContacts) return viaContacts;
    const viaTodo = todoRoute(request as unknown as Request, url, path, mailbox, body);
    if (viaTodo) return viaTodo;
    const box = (msFake.mailboxes[mailbox] ??= []);
    const find = (id: string) => box.find((m) => m.id === decodeURIComponent(id));
    let m: RegExpExecArray | null;
    if (path === "messages" && request.method === "GET") return list(box, url);
    if ((m = /^mailFolders\/([a-z]+)\/messages$/.exec(path))) return list(box, url, m[1]);
    if (path === "messages" && request.method === "POST") {
      const id = `draft-${++msFake.drafts}`;
      const d = { ...msMessage({ id, conv: `conv-${id}`, from: mailbox, to: "x@example.test", subject: body.subject ?? "", body: body.body?.content ?? "", folder: "drafts", isDraft: true, isRead: true }), ...body };
      box.push(d);
      return HttpResponse.json(d, { status: 201 });
    }
    if ((m = /^messages\/([^/]+)\/(createReply|createReplyAll|createForward)$/.exec(path))) {
      const orig = find(m[1]);
      if (!orig) return err(404, "not found");
      const id = `draft-${++msFake.drafts}`;
      const to = m[2] === "createForward" ? body.toRecipients : [orig.from!];
      const cc = m[2] === "createReplyAll" ? (orig.ccRecipients ?? []) : [];
      const d = { ...msMessage({ id, conv: orig.conversationId, from: mailbox, to: "x@example.test", subject: `RE: ${orig.subject}`, body: body.comment ?? "", folder: "drafts", isDraft: true, isRead: true }), toRecipients: to, ccRecipients: cc };
      // Without a comment Exchange returns the quoted original as HTML.
      if (body.comment === undefined) d.body = { contentType: "html", content: `<html><body><div id="quote">${orig.body.content}</div></body></html>` };
      box.push(d);
      return HttpResponse.json(d, { status: 201 });
    }
    if ((m = /^messages\/([^/]+)\/move$/.exec(path))) {
      const msg = find(m[1]);
      if (!msg) return err(404, "not found");
      msg.parentFolderId = folderId(body.destinationId);
      return HttpResponse.json(msg, { status: 201 });
    }
    if ((m = /^messages\/([^/]+)\/send$/.exec(path))) {
      const msg = find(m[1]);
      if (!msg) return err(404, "not found");
      msg.isDraft = false;
      msg.parentFolderId = FOLDER_IDS.sentitems;
      return new HttpResponse(null, { status: 202 });
    }
    if ((m = /^messages\/([^/]+)\/attachments$/.exec(path))) {
      return HttpResponse.json({ value: [{ id: "msatt1", name: "invoice.pdf", contentType: "application/pdf", size: 1200, isInline: false }, { id: "inl", name: "logo.png", contentType: "image/png", size: 10, isInline: true }] });
    }
    if ((m = /^messages\/([^/]+)\/attachments\/([^/]+)$/.exec(path))) {
      if (url.searchParams.get("$select")) return HttpResponse.json({ id: m[2], size: msFake.attachmentSize });
      return HttpResponse.json({ "@odata.type": "#microsoft.graph.fileAttachment", id: m[2], name: "note.txt", size: msFake.attachmentSize, contentBytes: btoa("hello attachment") });
    }
    if ((m = /^messages\/([^/]+)$/.exec(path))) {
      const msg = find(m[1]);
      if (!msg) return err(404, "not found");
      if (request.method === "PATCH") {
        Object.assign(msg, body);
        return HttpResponse.json(msg);
      }
      if (request.method === "DELETE") {
        box.splice(box.indexOf(msg), 1);
        return new HttpResponse(null, { status: 204 });
      }
      // A webLink is only there when asked for, as in Graph.
      return HttpResponse.json(url.searchParams.get("$select")?.includes("webLink") ? { ...msg, webLink: `https://outlook.example.test/owa/?ItemID=${encodeURIComponent(msg.id)}` } : msg);
    }
    if (path === "outlook/masterCategories") {
      if (request.method === "POST") {
        msFake.categories.push(body.displayName);
        return HttpResponse.json({ id: "cat-new", displayName: body.displayName, color: body.color }, { status: 201 });
      }
      return HttpResponse.json({ value: msFake.categories.map((displayName, i) => ({ id: `cat-${i}`, displayName, color: "preset0" })) });
    }
    if (path === "mailFolders/inbox/messageRules") {
      if (request.method === "POST") return HttpResponse.json({ id: "rule-1", ...body }, { status: 201 });
      return HttpResponse.json({ value: [] });
    }
    return err(404, `unhandled ${path}`);
  }),
];

useHandlers(...handlers);
