// Fake Microsoft for tests, registered with useHandlers() from fake-google.ts so one fetch replacement serves both.
// State lives on `msFake`: call msFake.reset() between tests and read msFake.calls to see what the server sent. All values are fake.
import { HttpResponse, http } from "msw";
import { registerGoogleArea, useHandlers } from "./fake-google";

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
  replyTo?: Addr[];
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

/** One OneDrive file or folder in the fake. `parent` is a folder id or DRIVE_ROOT. */
export type FakeDriveItem = {
  id: string;
  name: string;
  parent: string;
  folder?: true;
  mime?: string;
  content?: Uint8Array;
  modified?: string;
  shared?: boolean;
  // Graph permission objects, returned as they are by GET permissions.
  permissions?: unknown[];
  trashed?: boolean;
  // A shortcut to a folder in another person's drive, as "Add shortcut to My files" makes.
  remote?: true;
  // Leave size out of the item's metadata, as Graph can.
  noSize?: boolean;
  // Serve this many bytes from the download host as a stream instead of `content`.
  streamBytes?: number;
  eTag?: string;
};

export const DRIVE_ROOT = "drive-root";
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

// Calendar. An event is stored as Graph returns it (start and end in UTC, as when no outlook.timezone preference is sent), plus the calendar it is in.
export type FakeCalendar = { id: string; name: string; isDefaultCalendar: boolean; canEdit: boolean };
export type FakeEvent = Record<string, any> & { id: string; calendarId: string; start: { dateTime: string; timeZone: string }; end: { dateTime: string; timeZone: string } };

const utcWall = (ms: number) => `${new Date(ms).toISOString().slice(0, 19)}.0000000`;

// Wall clock in a zone to an instant, by trying offsets until the zone agrees. Independent of the code under test.
function wallToMs(wallTime: string, zone: string): number {
  // Graph takes Windows zone names as well as IANA ones.
  const timeZone = zone === "AUS Eastern Standard Time" ? "Australia/Sydney" : zone;
  const asUtc = Date.parse(`${wallTime.slice(0, 19)}Z`);
  if (/^utc$/i.test(timeZone)) return asUtc;
  const offsetAt = (ms: number) => {
    const name = new Intl.DateTimeFormat("en-US", { timeZone, timeZoneName: "longOffset" }).formatToParts(ms).find((p) => p.type === "timeZoneName")!.value;
    const m = /GMT(?:([+-])(\d\d):(\d\d))?/.exec(name)!;
    return m[1] ? (m[1] === "-" ? -1 : 1) * (Number(m[2]) * 60 + Number(m[3])) * 60_000 : 0;
  };
  for (const guess of [asUtc - offsetAt(asUtc), asUtc - offsetAt(asUtc - offsetAt(asUtc))]) if (guess + offsetAt(guess) === asUtc) return guess;
  return asUtc - offsetAt(asUtc);
}

/**
 * An event as Graph holds it. `start` and `end` are ISO 8601 with an offset, or dates for an all-day event.
 * `localMidnight` (minutes east of UTC) stores an all-day event as the instant of its local midnight, as Exchange does for an event made in Outlook.
 */
export function msEvent(e: {
  id: string;
  calendar?: string;
  subject: string;
  start: string;
  end: string;
  allDay?: boolean;
  localMidnight?: number;
  zone?: string;
  location?: string;
  body?: string;
  attendees?: { email: string; name?: string; response?: string }[];
  organizer?: string;
  isOrganizer?: boolean;
  recurrence?: unknown;
  type?: string;
  seriesMasterId?: string;
  showAs?: string;
  cancelled?: boolean;
  response?: string;
}): FakeEvent {
  const ms = (s: string) => (e.allDay ? Date.parse(`${s}T00:00:00Z`) - (e.localMidnight ?? 0) * 60_000 : Date.parse(s));
  return {
    id: e.id,
    calendarId: e.calendar ?? "cal-main",
    subject: e.subject,
    start: { dateTime: utcWall(ms(e.start)), timeZone: "UTC" },
    end: { dateTime: utcWall(ms(e.end)), timeZone: "UTC" },
    isAllDay: e.allDay ?? false,
    isCancelled: e.cancelled ?? false,
    location: { displayName: e.location ?? "" },
    body: { contentType: "text", content: e.body ?? "" },
    bodyPreview: (e.body ?? "").slice(0, 255),
    attendees: (e.attendees ?? []).map((a) => ({ type: "required", status: { response: a.response ?? "none" }, emailAddress: { name: a.name ?? a.email, address: a.email } })),
    organizer: { emailAddress: { name: e.organizer ?? "Organiser", address: e.organizer ?? "organiser@example.test" } },
    isOrganizer: e.isOrganizer ?? false,
    webLink: `https://outlook.test/calendar/item/${e.id}`,
    originalStartTimeZone: e.zone ?? "UTC",
    recurrence: e.recurrence ?? null,
    type: e.type ?? "singleInstance",
    ...(e.seriesMasterId ? { seriesMasterId: e.seriesMasterId } : {}),
    showAs: e.showAs ?? "busy",
    responseStatus: { response: e.response ?? "notResponded" },
  };
}

export function msDriveItem(i: { id: string; name: string; parent?: string; folder?: true; text?: string; bytes?: Uint8Array; mime?: string; shared?: boolean; permissions?: unknown[]; noSize?: boolean; streamBytes?: number; eTag?: string }): FakeDriveItem {
  const content = i.folder ? undefined : (i.bytes ?? new TextEncoder().encode(i.text ?? ""));
  return { id: i.id, name: i.name, parent: i.parent ?? DRIVE_ROOT, folder: i.folder, mime: i.mime ?? "text/plain", content, shared: i.shared, permissions: i.permissions, noSize: i.noSize, streamBytes: i.streamBytes, eTag: i.eTag };
}

export const msFake = {
  // code -> who signs in and what they grant.
  codes: {} as Record<string, { id: string; email: string; scope: string; refresh?: string; mailNull?: boolean; tid?: string }>,
  users: {} as Record<string, { id: string; mail: string | null; userPrincipalName: string }>,
  mailboxes: {} as Record<string, FakeMsg[]>,
  rules: {} as Record<string, Record<string, unknown>[]>,
  // Calendars and events per mailbox. A mailbox with no calendars set has one default calendar, "cal-main".
  calendars: {} as Record<string, FakeCalendar[]>,
  calendarPageSize: Infinity,
  events: {} as Record<string, FakeEvent[]>,
  // OneDrive items per mailbox, and the upload sessions that createUploadSession has handed out.
  drives: {} as Record<string, FakeDriveItem[]>,
  uploads: {} as Record<string, { mailbox: string; parent: string; name: string; conflict: string; itemId?: string }>,
  driveNext: 0,
  categories: ["Clients"],
  invalidGrant: new Set<string>(),
  unauthorized: new Set<string>(),
  // Accounts that sign in but have no Exchange mailbox, as a user without a mail licence.
  noMailbox: new Set<string>(),
  // Profile photos: "sized" answers photos/96x96, "plain" only photo/$value, as personal accounts do.
  photos: {} as Record<string, "sized" | "plain">,
  // When true, every refresh hands back a new refresh token, as Entra does.
  rotate: false,
  calls: [] as { method: string; path: string; query: Record<string, string>; body: any; mailbox: string; kind: "graph" | "token" | "batch" | "upload" | "download"; prefer?: string; authorization?: string; ifMatch?: string }[],
  // Bytes the download host has handed out from streamed items.
  downloadPulled: 0,
  // Where /content redirects to; a test may set a non-https address.
  downloadBase: "https://download.test",
  uploadBase: "https://upload.test",
  // Paths to answer once with 429 and Retry-After: 0.
  throttleOnce: new Set<string>(),
  // Paths to answer once with 503.
  unavailableOnce: new Set<string>(),
  partialDriveInvite: false,
  attachmentSize: 16,
  // Contacts and ranked people per mailbox. contactFolders are shared by every mailbox.
  contacts: {} as Record<string, FakeContact[]>,
  deletedContacts: {} as Record<string, FakeContact[]>,
  contactFolders: [{ id: CONTACT_FOLDER, displayName: "Contacts" }] as { id: string; displayName: string; parentFolderId?: string }[],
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
  todoUtcResponses: new Set<string>(),
  // Mailboxes whose To Do keeps the date of a due time and drops the time, as a personal account did.
  todoDateOnly: new Set<string>(),
  todoSeq: 0,
  tokenForms: [] as Record<string, string>[],
  drafts: 0,
  newEvents: 0,
  reset() {
    this.codes = {};
    this.users = {};
    this.mailboxes = {};
    this.rules = {};
    this.calendars = {};
    this.calendarPageSize = Infinity;
    this.events = {};
    this.drives = {};
    this.uploads = {};
    this.driveNext = 0;
    this.categories = ["Clients"];
    this.invalidGrant.clear();
    this.unauthorized.clear();
    this.noMailbox.clear();
    this.photos = {};
    this.rotate = false;
    this.calls = [];
    this.tokenForms = [];
    this.drafts = 0;
    this.newEvents = 0;
    this.downloadPulled = 0;
    this.downloadBase = "https://download.test";
    this.uploadBase = "https://upload.test";
    this.throttleOnce.clear();
    this.unavailableOnce.clear();
    this.partialDriveInvite = false;
    this.attachmentSize = 16;
    this.contacts = {};
    this.contactFolders = [{ id: CONTACT_FOLDER, displayName: "Contacts" }];
    this.people = {};
    this.deletedContacts = {};
    this.peopleDenied.clear();
    this.contactSeq = 0;
    this.todoLists = {};
    this.todoTasks = {};
    this.timeZones = {};
    this.settingsDenied.clear();
    this.todoUtcResponses.clear();
    this.todoDateOnly.clear();
    this.todoSeq = 0;
  },
};

// Access tokens are "msat-" + the refresh token; refresh tokens are "msrt-<email>" plus "~n" after rotation.
const mailboxOf = (req: Request) => (req.headers.get("authorization") ?? "").replace("Bearer msat-msrt-", "").replace(/~\d+$/, "");

const err = (status: number, message: string) => HttpResponse.json({ error: { code: "x", message } }, { status });
const folderId = (name: string) => FOLDER_IDS[name] ?? name;

type Match = (m: FakeMsg) => boolean;

/**
 * Outlook's search language. Measured on a real account on 28 Dec 2026: two conditions on the same field with only a space between them mean OR,
 * AND between them means both, and received takes >=, <, > and <=. From the documentation: AND binds before OR, "-" and NOT exclude, operators are in
 * capitals. Returns null for what the documentation calls invalid: an operator with nothing beside it or a bracket without its pair.
 */
export function outlookSearch(text: string): Match | null {
  const tokens = text.match(/[()]|-(?=[^\s])|(?:[a-z]+(?::|>=|<=|>|<|=))?"[^"]*"|[^\s()]+/gi) ?? [];
  let i = 0;
  const same = (a: string, b: string) => a !== "" && a === b;
  type Part = { field: string; match: Match };
  const term = (token: string): Part => {
    const [, field = "", op = "", raw] = /^(?:([a-z]+)(:|>=|<=|>|<|=))?(.*)$/is.exec(token)!;
    const val = raw.replace(/^"|"$/g, "").toLowerCase();
    const people = (list: (Addr | undefined)[] = []) => list.some((p) => `${p?.emailAddress.name ?? ""} ${p?.emailAddress.address}`.toLowerCase().includes(val));
    const on: Record<string, Match> = {
      from: (m) => people([m.from]),
      to: (m) => people(m.toRecipients),
      cc: (m) => people(m.ccRecipients),
      subject: (m) => m.subject.toLowerCase().includes(val),
      body: (m) => m.body.content.toLowerCase().includes(val),
      hasattachments: (m) => m.hasAttachments === (val === "true"),
      received: (m) => {
        const at = m.receivedDateTime.slice(0, 10);
        return op === ">=" ? at >= val : op === "<" ? at < val : op === ">" ? at > val : op === "<=" ? at <= val : at === val;
      },
    };
    const name = field.toLowerCase();
    if (on[name]) return { field: name, match: on[name] };
    const word = token.replace(/"/g, "").toLowerCase();
    return { field: "", match: (m) => `${m.subject} ${m.body.content}`.toLowerCase().includes(word) || [m.from, ...(m.toRecipients ?? []), ...(m.ccRecipients ?? [])].some((p) => p?.emailAddress.address.toLowerCase() === word) };
  };
  const unit = (): Part | null => {
    const token = tokens[i++];
    if (token === undefined || token === ")" || token === "AND" || token === "OR") return null;
    if (token === "-" || token === "NOT") {
      // The real one was seen to answer nothing for a "-" before brackets.
      const none = token === "-" && tokens[i] === "(";
      const x = unit();
      return x && { field: "", match: (m) => !none && !x.match(m) };
    }
    if (token !== "(") return term(token);
    const x = any();
    return x && tokens[i++] === ")" ? { field: "", match: x } : null;
  };
  // Units with a space between them: those on the same field are one condition that any of them meets.
  const run = (): Match | null => {
    const parts: Part[] = [];
    do {
      const x = unit();
      if (!x) return null;
      const like = parts.find((p) => same(p.field, x.field));
      if (like) {
        const before = like.match;
        like.match = (m) => before(m) || x.match(m);
      } else parts.push(x);
    } while (i < tokens.length && ![")", "AND", "OR"].includes(tokens[i]));
    return (m) => parts.every((p) => p.match(m));
  };
  const joined = (word: string, next: () => Match | null, both: (a: boolean, b: boolean) => boolean) => (): Match | null => {
    let left = next();
    while (left && tokens[i] === word) {
      i++;
      const right = next();
      const l: Match = left;
      left = right && ((m) => both(l(m), right(m)));
    }
    return left;
  };
  const all = joined("AND", run, (a, b) => a && b);
  const any = joined("OR", all, (a, b) => a || b);
  const match = any();
  return i === tokens.length ? match : null;
}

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
    const match = outlookSearch(search.replace(/^"|"$/g, "").replace(/\\(["\\])/g, "$1"));
    if (!match) return err(400, "Syntax error in the search text");
    // Newest first, whatever the order in the mailbox.
    out = out.filter(match).sort((a, b) => b.receivedDateTime.localeCompare(a.receivedDateTime));
    // Real Graph left Deleted Items out of a mailbox-wide $search (seen 9 Dec 2026).
    if (!folder) out = out.filter((m) => m.parentFolderId !== FOLDER_IDS.deleteditems);
  }
  const order = url.searchParams.get("$orderby");
  if (order) out.sort((a, b) => (order.endsWith(" asc") ? a.receivedDateTime.localeCompare(b.receivedDateTime) : b.receivedDateTime.localeCompare(a.receivedDateTime)));
  const top = Number(url.searchParams.get("$top") ?? 10);
  const skip = Number(url.searchParams.get("$skip") ?? 0);
  out = out.slice(skip);
  const next = new URL(url);
  next.searchParams.set("$skip", String(skip + top));
  return HttpResponse.json({ value: out.slice(0, top), ...(out.length > top ? { "@odata.nextLink": next.toString() } : {}) });
}

const pick = (o: Record<string, any>, select: string | null) => {
  if (!select) return o;
  const keep = new Set(["id", ...select.split(",")]);
  return Object.fromEntries(Object.entries(o).filter(([k]) => keep.has(k)));
};
const publicEvent = (e: FakeEvent) => {
  const { calendarId: _calendarId, ...rest } = e;
  return rest;
};

// One page of `all`, with a next link that carries $skip as Graph's do.
function paged(all: Record<string, any>[], url: URL, path: string) {
  const top = Number(url.searchParams.get("$top") ?? 10);
  const skip = Number(url.searchParams.get("$skip") ?? 0);
  const select = url.searchParams.get("$select");
  const next = new URL(`https://graph.test/v1.0/me/${path}`);
  for (const [k, v] of url.searchParams) next.searchParams.set(k, v);
  next.searchParams.set("$skip", String(skip + top));
  return HttpResponse.json({ value: all.slice(skip, skip + top).map((o) => pick(o, select)), ...(all.length > skip + top ? { "@odata.nextLink": next.toString() } : {}) });
}

// Calendar paths of Graph under /me. Returns undefined for a path that is not a calendar one.
function calendarRoute(request: Request, url: URL, path: string, mailbox: string, body: any) {
  const cals = (msFake.calendars[mailbox] ??= [{ id: "cal-main", name: "Calendar", isDefaultCalendar: true, canEdit: true }]);
  const events = (msFake.events[mailbox] ??= []);
  const main = cals.find((c) => c.isDefaultCalendar)!;
  let m: RegExpExecArray | null;
  if (path === "calendars" && request.method === "GET") return paged(cals, url, path);
  if (path === "calendar" && request.method === "GET") return HttpResponse.json(main);
  if ((m = /^(?:calendars\/([^/]+)\/|calendar\/)?calendarView$/.exec(path)) && request.method === "GET") {
    const cal = m[1] ? cals.find((c) => c.id === decodeURIComponent(m![1])) : main;
    if (!cal) return err(404, "The specified object was not found in the store.");
    const from = Date.parse(url.searchParams.get("startDateTime") ?? "");
    const to = Date.parse(url.searchParams.get("endDateTime") ?? "");
    if (Number.isNaN(from) || Number.isNaN(to)) return err(400, "startDateTime and endDateTime are required");
    const inView = events
      .filter((e) => e.calendarId === cal.id && Date.parse(`${e.start.dateTime.slice(0, 19)}Z`) < to && Date.parse(`${e.end.dateTime.slice(0, 19)}Z`) > from)
      .sort((a, b) => a.start.dateTime.localeCompare(b.start.dateTime));
    if (Number.isFinite(msFake.calendarPageSize)) url.searchParams.set("$top", String(msFake.calendarPageSize));
    return paged(inView.map(publicEvent), url, path);
  }
  const create = /^(?:calendars\/([^/]+)\/)?events$/.exec(path);
  if (create && request.method === "POST") {
    const cal = create[1] ? cals.find((c) => c.id === decodeURIComponent(create[1])) : main;
    if (!cal) return err(404, "The specified object was not found in the store.");
    const id = `ev-new-${++msFake.newEvents}`;
    const ev = msEvent({ id, calendar: cal.id, subject: body.subject ?? "", start: "2026-01-01T00:00:00Z", end: "2026-01-01T00:00:00Z", isOrganizer: true, organizer: mailbox });
    applyEvent(ev, body);
    events.push(ev);
    return HttpResponse.json(publicEvent(ev), { status: 201 });
  }
  if ((m = /^(?:calendars\/([^/]+)\/)?events\/([^/]+)(?:\/(accept|tentativelyAccept|decline))?$/.exec(path))) {
    const ev = events.find((e) => e.id === decodeURIComponent(m![2]) && (!m![1] || e.calendarId === decodeURIComponent(m![1])));
    if (!ev) return err(404, "The specified object was not found in the store.");
    if (m[3] && request.method === "POST") {
      if (ev.isOrganizer) return err(400, "You can't respond to the meeting because you're the meeting organizer.");
      ev.responseStatus = { response: { accept: "accepted", tentativelyAccept: "tentativelyAccepted", decline: "declined" }[m[3]] };
      return new HttpResponse(null, { status: 202 });
    }
    if (request.method === "PATCH") {
      applyEvent(ev, body);
      return HttpResponse.json(publicEvent(ev));
    }
    if (request.method === "DELETE") {
      events.splice(events.indexOf(ev), 1);
      return new HttpResponse(null, { status: 204 });
    }
    if (request.method === "GET") {
      const out = { ...pick(publicEvent(ev), url.searchParams.get("$select")) } as Record<string, any>;
      if (/^calendar\b/.test(url.searchParams.get("$expand") ?? "")) out.calendar = { id: ev.calendarId };
      return HttpResponse.json(out);
    }
  }
  return undefined;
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
  if (path === "contactFolders" && request.method === "GET") return HttpResponse.json({ value: msFake.contactFolders.filter((f) => !f.parentFolderId) });
  if ((m = /^contactFolders\/([^/]+)\/childFolders$/.exec(path))) return HttpResponse.json({ value: msFake.contactFolders.filter((f) => f.parentFolderId === decodeURIComponent(m![1])) });
  const byAddress = (items: FakeContact[]) => {
    const mail = /address eq '((?:[^']|'')*)'/.exec(url.searchParams.get("$filter") ?? "");
    return mail ? items.filter((c) => (c.emailAddresses ?? []).some((e) => e.address.toLowerCase() === unquote(mail[1]).toLowerCase())) : items;
  };
  if ((m = /^contactFolders\/([^/]+)$/.exec(path))) {
    const folder = msFake.contactFolders.find((f) => f.id === decodeURIComponent(m![1]));
    return folder ? HttpResponse.json(folder) : err(404, "The specified object was not found in the store.");
  }
  if ((m = /^contactFolders\/([^/]+)\/contacts$/.exec(path))) {
    const folder = decodeURIComponent(m[1]);
    if (!msFake.contactFolders.some((f) => f.id === folder)) return err(404, "The specified folder could not be found in the store.");
    return request.method === "POST" ? create(folder) : page(byAddress(all.filter((c) => c.parentFolderId === folder)), url);
  }
  if (path === "contacts") {
    if (request.method === "POST") return create(CONTACT_FOLDER);
    // Graph's /me/contacts holds only the default Contacts folder.
    return page(byAddress(all.filter((c) => c.parentFolderId === CONTACT_FOLDER)), url);
  }
  if ((m = /^contacts\/([^/]+)$/.exec(path))) {
    // A deleted contact moves to Deleted Items, where its immutable id still reads it.
    const deleted = (msFake.deletedContacts[mailbox] ??= []);
    const c = [...all, ...deleted].find((x) => x.id === decodeURIComponent(m![1]));
    if (!c) return err(404, "The specified object was not found in the store.");
    if (request.method === "DELETE") {
      if (all.includes(c)) deleted.push(...all.splice(all.indexOf(c), 1));
      c.parentFolderId = FOLDER_IDS.deleteditems;
      return new HttpResponse(null, { status: 204 });
    }
    if (request.method === "PATCH") {
      if (badPhones(body)) return err(400, "Too many phone numbers");
      // As Graph does, a structured address is merged part by part: a part left out keeps its old value, and null clears it.
      const update = { ...body };
      for (const k of ["homeAddress", "businessAddress", "otherAddress"] as const) {
        const sent = update[k];
        if (!sent || typeof sent !== "object") continue;
        const merged: Record<string, unknown> = { ...c[k], ...sent };
        for (const [part, v] of Object.entries(merged)) if (v === null) delete merged[part];
        update[k] = merged;
      }
      Object.assign(c, update, { lastModifiedDateTime: "2026-11-25T00:00:00Z" });
    }
    return HttpResponse.json(c);
  }
  if (path === "people") {
    if (msFake.peopleDenied.has(mailbox)) return err(403, "Access is denied. Check credentials and try again.");
    const q = (url.searchParams.get("$search") ?? "").replace(/^"|"$/g, "").toLowerCase();
    const out = (msFake.people[mailbox] ?? [])
      .filter((p) => `${p.displayName} ${p.scoredEmailAddresses.map((e) => e.address).join(" ")}`.toLowerCase().includes(q))
      .map(({ subclass, ...p }) => ({ ...p, phones: p.phones ?? [], personType: { class: "Person", subclass } }));
    return page(out, url);
  }
  return undefined;
}

// What POST and PATCH on an event change. Times arrive as a wall clock plus a zone and are stored in UTC.
function applyEvent(ev: FakeEvent, body: any) {
  if (body.subject !== undefined) ev.subject = body.subject;
  if (body.isAllDay !== undefined) ev.isAllDay = body.isAllDay;
  for (const k of ["start", "end"] as const) {
    if (!body[k]) continue;
    ev[k] = { dateTime: utcWall(wallToMs(body[k].dateTime, body[k].timeZone)), timeZone: "UTC" };
    if (k === "start") ev.originalStartTimeZone = body[k].timeZone;
  }
  if (body.location) ev.location = { displayName: body.location.displayName };
  if (body.body) {
    ev.body = { contentType: "text", content: body.body.content };
    ev.bodyPreview = body.body.content.slice(0, 255);
  }
  if (body.attendees) ev.attendees = body.attendees.map((a: any) => ({ type: a.type, status: { response: "none" }, emailAddress: a.emailAddress }));
}

const driveJson = (box: FakeDriveItem[], i: FakeDriveItem) => ({
  id: i.id,
  name: i.name,
  ...(i.noSize ? {} : { size: i.folder ? 0 : (i.content?.length ?? 0) }),
  ...(i.folder ? { folder: { childCount: box.filter((c) => c.parent === i.id && !c.trashed).length } } : i.remote ? {} : { file: { mimeType: i.mime ?? "application/octet-stream" } }),
  ...(i.remote ? { remoteItem: { id: `remote-${i.id}`, folder: { childCount: 0 } } } : {}),
  createdDateTime: "2026-12-01T00:00:00Z",
  lastModifiedDateTime: i.modified ?? "2026-12-02T00:00:00Z",
  parentReference: { id: i.parent },
  webUrl: `https://onedrive.test/${i.id}`,
  eTag: i.eTag ?? '"rev-1"',
  ...(i.shared ? { shared: { scope: "users" } } : {}),
  createdBy: { user: { displayName: "Fake Owner" } },
});

// OneDrive's "rename" conflict behaviour: "a.txt" becomes "a 1.txt".
function freeName(box: FakeDriveItem[], parent: string, name: string) {
  const taken = (n: string) => box.some((c) => c.parent === parent && !c.trashed && c.name === n);
  if (!taken(name)) return name;
  const dot = name.lastIndexOf(".");
  const [stem, ext] = dot > 0 ? [name.slice(0, dot), name.slice(dot)] : [name, ""];
  for (let n = 1; ; n++) if (!taken(`${stem} ${n}${ext}`)) return `${stem} ${n}${ext}`;
}

function addDriveItem(box: FakeDriveItem[], parent: string, name: string, content: Uint8Array | undefined, folder?: true) {
  const item: FakeDriveItem = { id: `d-${++msFake.driveNext}`, name, parent, folder, content: folder ? undefined : content, mime: folder ? undefined : (/\.docx$/i.test(name) ? "application/vnd.openxmlformats-officedocument.wordprocessingml.document" : /\.pptx$/i.test(name) ? "application/vnd.openxmlformats-officedocument.presentationml.presentation" : /\.csv$/.test(name) ? "text/csv" : /\.txt$/.test(name) ? "text/plain" : "application/octet-stream") };
  box.push(item);
  return item;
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
  const due = (d: FakeDateTime | undefined) => (d && msFake.todoDateOnly.has(mailbox) ? { dateTime: `${d.dateTime.slice(0, 10)}T00:00:00.0000000`, timeZone: "UTC" } : stamp(d));
  if (/^todo\/lists(\/[^/]+)?$/.test(path) && url.searchParams.has("$select")) return err(400, "Invalid request");
  const out = (t: FakeTodoTask, expand: boolean) => {
    const { listId: _listId, linkedResources, ...rest } = t;
    const utc = (d: FakeDateTime | undefined): FakeDateTime | undefined => {
      const hours = d && { "E. Australia Standard Time": 10, "Pacific Standard Time": -8 }[d.timeZone];
      if (!d || !hours) return d;
      const instant = new Date(Date.parse(`${d.dateTime.slice(0, 19)}Z`) - hours * 60 * 60 * 1000);
      return { dateTime: `${instant.toISOString().slice(0, 19)}.0000000`, timeZone: "UTC" };
    };
    return { ...rest, ...(msFake.todoUtcResponses.has(mailbox) ? { dueDateTime: utc(t.dueDateTime), reminderDateTime: utc(t.reminderDateTime) } : {}), ...(expand ? { linkedResources: linkedResources ?? [] } : {}) };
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
        dueDateTime: due(body.dueDateTime),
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
    if (!t) return err(400, "Parent folder specified does not contain a Task with given Id");
    if (request.method === "DELETE") {
      tasks.splice(tasks.indexOf(t), 1);
      return new HttpResponse(null, { status: 204 });
    }
    if (request.method === "PATCH") {
      const { dueDateTime, reminderDateTime, linkedResources: _l, ...rest } = body;
      Object.assign(t, rest, { lastModifiedDateTime: "2026-12-02T00:00:00Z" });
      if (dueDateTime !== undefined) t.dueDateTime = due(dueDateTime);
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
    return HttpResponse.json({ access_token: `msat-${c.refresh ?? `msrt-${c.email}`}`, token_type: "Bearer", expires_in: 3600, scope: c.scope, refresh_token: c.refresh, id_token: c.tid ? `x.${btoa(JSON.stringify({ tid: c.tid }))}.x` : "unused" });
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
  http.put("https://upload.test/session/:n", async ({ request, params }) => {
    const session = msFake.uploads[String(params.n)];
    const bytes = new Uint8Array(await request.arrayBuffer());
    msFake.calls.push({ method: "PUT", path: `upload/${params.n}`, query: {}, body: { bytes: bytes.length, range: request.headers.get("content-range") }, mailbox: session?.mailbox ?? "", kind: "upload", authorization: request.headers.get("authorization") ?? "" });
    if (!session) return err(404, "session not found");
    const m = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(request.headers.get("content-range") ?? "");
    if (!m || Number(m[1]) !== 0 || Number(m[2]) !== bytes.length - 1 || Number(m[3]) !== bytes.length) return err(416, "bad range");
    const box = (msFake.drives[session.mailbox] ??= []);
    if (session.itemId) {
      const item = box.find(i => i.id === session.itemId && !i.trashed);
      if (!item || item.folder) return err(404, "itemNotFound");
      item.content = bytes;
      item.eTag = `"rev-${++msFake.driveNext + 1}"`;
      return HttpResponse.json(driveJson(box, item));
    }
    if (session.conflict !== "rename" && box.some((c) => c.parent === session.parent && !c.trashed && c.name === session.name)) return err(409, "nameAlreadyExists");
    return HttpResponse.json(driveJson(box, addDriveItem(box, session.parent, freeName(box, session.parent, session.name), bytes)), { status: 201 });
  }),
  // The pre-authenticated download host Graph redirects /content to. It needs no token, so it records the one it was sent.
  http.get("https://download.test/:mailbox/:id", ({ request, params }) => {
    const mailbox = String(params.mailbox);
    msFake.calls.push({ method: "GET", path: `download/${params.id}`, query: {}, body: undefined, mailbox, kind: "download", authorization: request.headers.get("authorization") ?? "" });
    const item = (msFake.drives[mailbox] ?? []).find((i) => i.id === params.id && !i.trashed);
    if (!item || item.folder) return err(404, "itemNotFound");
    if (item.streamBytes === undefined) return new HttpResponse(item.content, { headers: { "content-type": item.mime ?? "application/octet-stream" } });
    let left = item.streamBytes;
    const body = new ReadableStream<Uint8Array>({
      pull(c) {
        if (left <= 0) return c.close();
        const n = Math.min(left, 65536);
        left -= n;
        msFake.downloadPulled += n;
        c.enqueue(new Uint8Array(n));
      },
    });
    return new HttpResponse(body, { headers: { "content-type": item.mime ?? "application/octet-stream" } });
  }),
  http.all(/^https:\/\/graph\.test\/v1\.0\/me\/drive(\/.*)?$/, async ({ request }) => {
    const url = new URL(request.url);
    const path = url.pathname.replace(/^\/v1\.0\/me\//, "");
    const mailbox = mailboxOf(request as unknown as Request);
    const text = request.method === "GET" || request.method === "DELETE" ? "" : await request.text();
    const body = text ? JSON.parse(text) : undefined;
    msFake.calls.push({ method: request.method, path, query: Object.fromEntries(url.searchParams), body, mailbox, kind: "graph", prefer: request.headers.get("prefer") ?? "", ifMatch: request.headers.get("if-match") ?? undefined });
    if (msFake.unauthorized.has(mailbox)) return err(401, "InvalidAuthenticationToken");
    const box = (msFake.drives[mailbox] ??= []);
    const live = (id: string) => box.find((i) => i.id === id && !i.trashed);
    const page = (items: FakeDriveItem[]) => {
      const top = Number(url.searchParams.get("$top") ?? 200);
      return HttpResponse.json({ value: items.slice(0, top).map((i) => driveJson(box, i)), ...(items.length > top ? { "@odata.nextLink": "https://graph.test/v1.0/next" } : {}) });
    };
    let m: RegExpExecArray | null;
    if ((m = /^drive\/root\/search\(q='(.*)'\)$/.exec(path))) {
      const q = decodeURIComponent(m[1]).replace(/''/g, "'").toLowerCase();
      return page(box.filter((i) => !i.trashed && !i.folder && `${i.name} ${new TextDecoder().decode(i.content)}`.toLowerCase().includes(q)));
    }
    m = /^drive\/(?:root|items\/([^/:]+))(?::\/([^/]+):)?(?:\/([A-Za-z]+))?$/.exec(path);
    if (!m) return err(404, `unhandled ${path}`);
    const id = m[1] ? decodeURIComponent(m[1]) : DRIVE_ROOT;
    const name = m[2] ? decodeURIComponent(m[2]) : undefined;
    const op = m[3];
    if (id !== DRIVE_ROOT && !live(id)) return err(404, "itemNotFound");
    const item = id === DRIVE_ROOT ? undefined : live(id)!;
    if (name !== undefined) {
      if (op === "createUploadSession" && request.method === "POST") {
        const n = String(++msFake.driveNext);
        msFake.uploads[n] = { mailbox, parent: id, name, conflict: body?.item?.["@microsoft.graph.conflictBehavior"] ?? "fail" };
        return HttpResponse.json({ uploadUrl: `${msFake.uploadBase}/session/${n}`, expirationDateTime: "2026-12-12T00:00:00Z" });
      }
      if (op === "content" && request.method === "PUT") {
        const rename = url.searchParams.get("@microsoft.graph.conflictBehavior") === "rename";
        if (!rename && box.some((c) => c.parent === id && !c.trashed && c.name === name)) return err(409, "nameAlreadyExists");
        return HttpResponse.json(driveJson(box, addDriveItem(box, id, freeName(box, id, name), new Uint8Array())), { status: 201 });
      }
      return err(404, `unhandled ${path}`);
    }
    if (op === "children" && request.method === "GET") {
      const kids = box.filter((c) => c.parent === id && !c.trashed);
      if (url.searchParams.get("$orderby") === "name") kids.sort((a, b) => a.name.localeCompare(b.name));
      return page(kids);
    }
    if (op === "children" && request.method === "POST") {
      if (item && !item.folder) return err(400, "not a folder");
      if (box.some((c) => c.parent === id && !c.trashed && c.name === body.name)) return err(409, "nameAlreadyExists");
      return HttpResponse.json(driveJson(box, addDriveItem(box, id, body.name, undefined, true)), { status: 201 });
    }
    if (!item) return err(404, `unhandled ${path}`);
    if (op === "createUploadSession" && request.method === "POST") {
      const ifMatch = request.headers.get("if-match");
      if (ifMatch !== (item.eTag ?? '"rev-1"')) return err(412, "preconditionFailed");
      // As OneDrive answers: the item's own name is the conflict, so a session that must not replace is refused at once.
      if (body?.item?.["@microsoft.graph.conflictBehavior"] === "fail") return err(409, "nameAlreadyExists");
      const n = String(++msFake.driveNext);
      msFake.uploads[n] = { mailbox, parent: item.parent, name: item.name, conflict: body?.item?.["@microsoft.graph.conflictBehavior"] ?? "fail", itemId: item.id };
      return HttpResponse.json({ uploadUrl: `${msFake.uploadBase}/session/${n}`, expirationDateTime: "2026-12-12T00:00:00Z" });
    }
    if (op === "content" && request.method === "GET") {
      if (item.folder) return err(400, "folder has no content");
      if (url.searchParams.get("format") === "pdf") return new HttpResponse("pdf", { headers: { "content-type": "application/pdf" } });
      // Graph answers with a redirect to a pre-authenticated address on another host.
      return new HttpResponse(null, { status: 302, headers: { location: `${msFake.downloadBase}/${encodeURIComponent(mailbox)}/${encodeURIComponent(item.id)}` } });
    }
    if (op === "permissions" && request.method === "GET") return HttpResponse.json({ value: item.permissions ?? [] });
    if (op === "invite" && request.method === "POST") {
      const granted = (body.recipients as { email: string }[]).map((r, n) => ({ id: `perm-${item.id}-${(item.permissions ?? []).length + n}`, roles: body.roles, grantedToV2: { user: { displayName: r.email, email: r.email } } }));
      item.permissions = [...(item.permissions ?? []), ...granted];
      item.shared = true;
      const value = msFake.partialDriveInvite ? granted.map((p, i) => i === 0 ? { ...p, error: { code: "notAllowed", message: "Notification could not be sent" } } : p) : granted;
      return HttpResponse.json({ value }, { status: msFake.partialDriveInvite ? 207 : 200 });
    }
    if (op === undefined && request.method === "GET") return HttpResponse.json(driveJson(box, item));
    if (op === undefined && request.method === "DELETE") {
      item.trashed = true;
      return new HttpResponse(null, { status: 204 });
    }
    if (op === undefined && request.method === "PATCH") {
      const parent = body.parentReference?.id ?? item.parent;
      const next = body.name ?? item.name;
      if (parent !== DRIVE_ROOT && !live(parent)) return err(404, "itemNotFound");
      if (box.some((c) => c !== item && c.parent === parent && !c.trashed && c.name === next)) return err(409, "nameAlreadyExists");
      item.parent = parent;
      item.name = next;
      return HttpResponse.json(driveJson(box, item));
    }
    return err(404, `unhandled ${path}`);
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
      // Exchange answers the sender, also when that is the mailbox owner, and its reply to all lists the owner among the other people.
      const sender = orig.replyTo?.length ? orig.replyTo : [orig.from!];
      const to = m[2] === "createForward" ? body.toRecipients : m[2] === "createReplyAll" ? [...sender, ...(orig.toRecipients ?? [])] : sender;
      const cc = m[2] === "createReplyAll" ? (orig.ccRecipients ?? []) : [];
      const d = { ...msMessage({ id, conv: orig.conversationId, from: mailbox, to: "x@example.test", subject: `RE: ${orig.subject}`, body: body.comment ?? "", folder: "drafts", isDraft: true, isRead: true }), toRecipients: to, ccRecipients: cc, hasAttachments: m[2] === "createForward" && orig.hasAttachments };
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
      const rules = (msFake.rules[mailbox] ??= []);
      if (request.method === "POST") {
        const rule = { id: `rule-${rules.length + 1}`, ...body };
        rules.push(rule);
        return HttpResponse.json(rule, { status: 201 });
      }
      return HttpResponse.json({ value: rules });
    }
    const calendar = calendarRoute(request as unknown as Request, url, path, mailbox, body);
    if (calendar) return calendar;
    return err(404, `unhandled ${path}`);
  }),
];

useHandlers(...handlers);

export function registerMicrosoftArea(...routes: typeof handlers) {
  registerGoogleArea(...routes);
}
