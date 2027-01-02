// Fake Zoho for tests, registered with useHandlers() from fake-google.ts so one fetch replacement serves all three providers.
// State lives on `zohoFake`: call zohoFake.reset() between tests and read zohoFake.calls to see what the server sent. All values are fake.
// Shapes follow the live probe of 13 Dec 2026: string ids, HTML-escaped addresses, "Not Provided" for an empty Cc, no threadId on a
// message outside a conversation, reads only through the folder, no draft update or send in place, forward as a draft answers 500.
import { HttpResponse, http } from "msw";
import { useHandlers } from "./fake-google";

// Hosts for ZOHO_ACCOUNTS_BASE and ZOHO_MAIL_BASE in vitest.config.ts. They stand in for every data centre.
export const ZOHO_ACCOUNTS = "https://zohoaccounts.test";
export const ZOHO_MAIL = "https://zohomail.test";
export const ZOHO_CLIENT_ID = "1000.FAKEZOHOCLIENTID0000000000000";
export const ZOHO_CLIENT_SECRET = "fake-zoho-secret-value";

export const ZOHO_FOLDER_IDS = {
  inbox: "1001",
  drafts: "1002",
  templates: "1003",
  snoozed: "1004",
  sent: "1005",
  spam: "1006",
  trash: "1007",
  outbox: "1008",
  archive: "1009",
  // User folders report folderType "Inbox" too.
  projects: "1101",
  clients: "1102",
} as const;
export type ZohoFolderName = keyof typeof ZOHO_FOLDER_IDS;

const FOLDER_LIST = [
  { folderId: ZOHO_FOLDER_IDS.inbox, folderName: "Inbox", folderType: "Inbox" },
  { folderId: ZOHO_FOLDER_IDS.drafts, folderName: "Drafts", folderType: "Drafts" },
  { folderId: ZOHO_FOLDER_IDS.templates, folderName: "Templates", folderType: "Templates" },
  { folderId: ZOHO_FOLDER_IDS.snoozed, folderName: "Snoozed", folderType: "Snoozed" },
  { folderId: ZOHO_FOLDER_IDS.sent, folderName: "Sent", folderType: "Sent" },
  { folderId: ZOHO_FOLDER_IDS.spam, folderName: "Spam", folderType: "Spam" },
  { folderId: ZOHO_FOLDER_IDS.trash, folderName: "Trash", folderType: "Trash" },
  { folderId: ZOHO_FOLDER_IDS.outbox, folderName: "Outbox", folderType: "Outbox" },
  { folderId: ZOHO_FOLDER_IDS.projects, folderName: "Projects", folderType: "Inbox" },
  { folderId: ZOHO_FOLDER_IDS.clients, folderName: "Clients", folderType: "Inbox" },
  { folderId: ZOHO_FOLDER_IDS.archive, folderName: "Archive", folderType: "Archive" },
].map((f) => ({ ...f, path: `/${f.folderName}`, isArchived: 0, imapAccess: true, VW: false, HIDE: false, folderIcon: "default", URI: `${ZOHO_MAIL}/api/accounts/x/folders/${f.folderId}` }));

// An attachment with a `cid` is an inline image: listed only with includeInline, and not counted by hasAttachment.
export type FakeZohoAttachment = { attachmentId: string; attachmentName: string; attachmentSize: number; data: string; cid?: string };

export type FakeZohoMsg = {
  messageId: string;
  folderId: string;
  threadId?: string;
  subject: string;
  summary: string;
  sender: string;
  fromAddress: string;
  toAddress: string;
  ccAddress: string;
  receivedTime: string;
  sentDateInGMT: string;
  // "0" unread, "1" read.
  status: string;
  flagid: string;
  hasAttachment: string;
  priority: string;
  size: string;
  content: string;
  mailFormat: "html" | "plaintext";
  archived: boolean;
  labelIds: string[];
  attachments: FakeZohoAttachment[];
  // Extra headers for the header call, such as In-Reply-To, References and Bcc.
  headers: Record<string, string>;
};

// Zoho lists addresses as "Name"&lt;a@b&gt; and an empty list as "Not Provided".
function escapeList(list: string): string {
  const items = list.split(",").map((x) => x.trim()).filter(Boolean);
  if (!items.length) return "Not Provided";
  return items
    .map((item) => {
      const m = /^(.*?)\s*<([^<>]+)>$/.exec(item);
      return m ? `"${m[1].replace(/"/g, "")}"&lt;${m[2]}&gt;` : `&lt;${item}&gt;`;
    })
    .join(",");
}
const bare = (s: string) => (/<([^<>]+)>\s*$/.exec(s)?.[1] ?? s).trim();
const nameOf = (s: string) => (/^(.*?)\s*<[^<>]+>$/.exec(s)?.[1] ?? "").replace(/"/g, "").trim();

/** A message as the fake stores it. `from`, `to` and `cc` take "Name <a@b>" or "a@b", comma separated. */
export function zohoMessage(m: {
  id: string;
  folder?: ZohoFolderName;
  thread?: string;
  from: string;
  to: string;
  cc?: string;
  subject: string;
  body: string;
  html?: boolean;
  date?: string;
  read?: boolean;
  flag?: string;
  labels?: string[];
  attachments?: FakeZohoAttachment[];
  headers?: Record<string, string>;
  archived?: boolean;
}): FakeZohoMsg {
  const time = String(Date.parse(m.date ?? "2026-12-01T09:00:00Z"));
  return {
    messageId: m.id,
    folderId: ZOHO_FOLDER_IDS[m.folder ?? "inbox"],
    ...(m.thread ? { threadId: m.thread } : {}),
    subject: m.subject,
    summary: m.body.replace(/<[^>]+>/g, "").slice(0, 40),
    sender: nameOf(m.from) || bare(m.from),
    fromAddress: bare(m.from),
    toAddress: escapeList(m.to),
    ccAddress: escapeList(m.cc ?? ""),
    receivedTime: time,
    sentDateInGMT: time,
    status: m.read ? "1" : "0",
    flagid: m.flag ?? "flag_not_set",
    hasAttachment: m.attachments?.some((a) => !a.cid) ? "1" : "0",
    priority: "3",
    size: String(m.body.length),
    content: m.body,
    mailFormat: m.html ? "html" : "plaintext",
    archived: m.archived ?? false,
    labelIds: m.labels ?? [],
    attachments: m.attachments ?? [],
    headers: m.headers ?? {},
  };
}

/** A WorkDrive file or folder as the real service describes one in My Folders. `owner` is one number for the whole account and never the user's own. */
export const zohoResource = (zuid: number | string, id: string, attributes: Record<string, unknown> = {}) => ({
  type: "files", id,
  attributes: {
    name: id, type: "file", is_folder: attributes.type === "folder", status: 1, is_published: false, role_id: 1,
    creator: String(zuid), created_by: "Zoho User", owner: "1029384756", parent_id: "space", library_id: "space", org_id: "org", share_data: [], ...attributes,
  },
});
/** My Folders itself, which /files does not call a folder. */
export const zohoPrivateSpace = (zuid: number | string) => zohoResource(zuid, "space", { type: "privatespace", parent_id: "org", library_id: "org-library" });

export interface FakeZohoMailbox {
  accountId: string;
  zuid: number;
  email: string;
  messages: FakeZohoMsg[];
  labels: { labelId: string; displayName: string; color: string }[];
}

type Call = { method: string; path: string; query: Record<string, string>; body: any; mailbox: string; kind: "mail" | "token" | "revoke" };

/** Contacts says "none" and "no such record" with HTTP 200 and a 404 in the body. */
const nothingFound = (resource: string) => HttpResponse.json({ status_code: 404, resource_name: resource, errors: [{ resource }] });

export const zohoFake = {
  // code -> who signs in and what they grant.
  codes: {} as Record<string, { zuid: number; email: string; scope: string; refresh?: string }>,
  // Keyed by address.
  mailboxes: {} as Record<string, FakeZohoMailbox>,
  // Refresh tokens Zoho no longer accepts (answered with invalid_code).
  invalidCode: new Set<string>(),
  // Mailboxes whose access tokens are refused, as an expired one is.
  unauthorized: new Set<string>(),
  // Answer the next token request with Zoho's "too many requests" refusal.
  tokenLimited: false,
  // Paths (after /api) to answer once as throttled: "429" with Retry-After 0, or "text" as a 400 that says the limit was reached.
  throttleOnce: new Map<string, "429" | "text">(),
  failOnce: new Map<string, { status: number; detail: string }>(),
  // Which revoke path accepts a token; "none" refuses both.
  revokeAt: "token/revoke" as "token/revoke" | "revoke/token" | "none",
  revoked: [] as string[],
  // Mail sent through POST /messages without mode: the request body as received.
  sent: [] as any[],
  // Answer the next send with this HTTP status instead of sending.
  failSend: 0,
  sendResponse: undefined as Record<string, unknown> | undefined,
  // Answer draft deletes with 500.
  failDelete: false,
  uploads: {} as Record<string, { name: string; bytes: Uint8Array; path: string }>,
  calls: [] as Call[],
  serviceCalls: [] as { host: string; path: string; mailbox: string }[],
  serviceError: false,
  taskRows: {} as Record<string, any[]>,
  taskTrash: {} as Record<string, any[]>,
  contactRows: {} as Record<string, any[]>,
  categoryRows: {} as Record<string, { category_id: string; category_name: string }[]>,
  calendarEvents: {} as Record<string, any[]>,
  // Busy times as Zoho sends them, for example 20261215T100000+0530.
  freeBusy: {} as Record<string, { startTime: string; endTime: string; fbtype: string }[]>,
  workdriveFiles: {} as Record<string, any[]>,
  // External share links by file or folder id, as `attributes` of each link.
  workdriveLinks: {} as Record<string, Record<string, unknown>[]>,
  // Direct shares, in the same way.
  workdriveShares: {} as Record<string, Record<string, unknown>[]>,
  /** Ids whose details answer 500. */
  workdriveDown: new Set<string>(),
  rejectServiceTokenOnce: false,
  tokenForms: [] as Record<string, string>[],
  seq: 0,
  reset() {
    this.codes = {};
    this.mailboxes = {};
    this.invalidCode.clear();
    this.unauthorized.clear();
    this.tokenLimited = false;
    this.throttleOnce.clear();
    this.failOnce.clear();
    this.revokeAt = "token/revoke";
    this.revoked = [];
    this.sent = [];
    this.failSend = 0;
    this.sendResponse = undefined;
    this.failDelete = false;
    this.uploads = {};
    this.calls = [];
    this.serviceCalls = [];
    this.serviceError = false;
    this.taskRows = {};
    this.taskTrash = {};
    this.contactRows = {};
    this.categoryRows = {};
    this.calendarEvents = {};
    this.freeBusy = {};
    this.workdriveFiles = {};
    this.workdriveLinks = {};
    this.workdriveShares = {};
    this.workdriveDown.clear();
    this.rejectServiceTokenOnce = false;
    this.tokenForms = [];
    this.seq = 0;
  },
  /** The mailbox for an address, made empty on first use. */
  mailbox(email: string): FakeZohoMailbox {
    const n = Object.keys(this.mailboxes).length + 1;
    return (this.mailboxes[email] ??= { accountId: `5550000000000${n}`, zuid: 7770000 + n, email, messages: [], labels: [{ labelId: "4400000000001", displayName: "Clients", color: "#ffd700" }] });
  },
  /** Calls to the mail API, with `path` relative to /api/accounts/<accountId>. */
  mailCalls(email?: string) {
    return this.calls.filter((c) => c.kind === "mail" && (!email || c.mailbox === email));
  },
};

const nextId = () => String(9_100_000_000_000 + ++zohoFake.seq);

const ok = (data?: unknown, code = 200) => HttpResponse.json({ status: { code, description: "success" }, ...(data !== undefined ? { data } : {}) }, { status: code });
const fail = (status: number, data: Record<string, string>, description = status === 500 ? "Internal Error" : "Invalid Input") => HttpResponse.json({ status: { code: status, description }, data }, { status });

// Access tokens are "zat-" + the refresh token; refresh tokens are "zrt-<email>".
const mailboxOf = (req: Request) => (req.headers.get("authorization") ?? "").replace(/^Zoho-oauthtoken zat-zrt-/, "");

const summaryItem = (q: URLSearchParams) => (m: FakeZohoMsg) => {
  const item: Record<string, unknown> = listItem(m);
  if (q.get("includeto") !== "true") delete item.toAddress;
  return item;
};

const listItem = (m: FakeZohoMsg) => {
  const { content: _c, mailFormat: _f, archived: _a, labelIds: _l, attachments: _t, headers: _h, threadId, ...rest } = m;
  return { ...rest, calendarType: 0, status2: "0", hasInline: "false", ...(threadId ? { threadId, threadCount: "2" } : {}) };
};

function parseDmy(s: string): number {
  const m = /^(\d{2})-([A-Za-z]{3})-(\d{4})$/.exec(s);
  if (!m) return NaN;
  const month = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"].indexOf(m[2].toLowerCase());
  return month < 0 ? NaN : Date.UTC(Number(m[3]), month, Number(m[1]));
}

// Search keys are terms joined with "::". A bare word is refused, as the live API refused it.
// Spam and Trash are searched only with inclspamtrash:true, as Zoho documents.
function search(box: FakeZohoMailbox, key: string): FakeZohoMsg[] | null {
  if (key.includes(":or:")) return [];
  const terms = key.split("::");
  let out = terms.includes("inclspamtrash:true") ? [...box.messages] : box.messages.filter((m) => m.folderId !== ZOHO_FOLDER_IDS.spam && m.folderId !== ZOHO_FOLDER_IDS.trash);
  for (const term of terms) {
    if (term === "inclspamtrash:true") continue;
    const i = term.indexOf(":");
    if (i <= 0) {
      if (term === "newMails") {
        out = out.filter((m) => m.status === "0");
        continue;
      }
      return null;
    }
    const op = term.slice(0, i).toLowerCase();
    const val = term.slice(i + 1).replace(/^"|"$/g, "").toLowerCase();
    const has = (s: string) => s.toLowerCase().includes(val);
    if (op === "subject") out = out.filter((m) => has(m.subject));
    else if (op === "sender") out = out.filter((m) => has(m.fromAddress) || has(m.sender));
    else if (op === "to") out = out.filter((m) => has(m.toAddress));
    else if (op === "cc") out = out.filter((m) => has(m.ccAddress));
    else if (op === "entire") out = out.filter((m) => has(m.subject) || has(m.content) || has(m.fromAddress));
    else if (op === "in") out = out.filter((m) => FOLDER_LIST.find((f) => f.folderId === m.folderId)?.folderName.toLowerCase() === val);
    else if (op === "has" && val === "attachment") out = out.filter((m) => m.attachments.length > 0);
    else if (op === "has" && val === "flags") out = out.filter((m) => m.flagid !== "flag_not_set");
    else if (op === "fromdate") out = out.filter((m) => Number(m.receivedTime) >= parseDmy(term.slice(i + 1)));
    else if (op === "todate") out = out.filter((m) => Number(m.receivedTime) < parseDmy(term.slice(i + 1)) + 86_400_000);
    else return null;
  }
  return out.sort((a, b) => Number(b.receivedTime) - Number(a.receivedTime));
}

function view(box: FakeZohoMailbox, q: URLSearchParams): FakeZohoMsg[] {
  let out = [...box.messages];
  const folderId = q.get("folderId");
  const threadId = q.get("threadId");
  if (folderId) out = out.filter((m) => m.folderId === folderId);
  if (threadId) {
    out = out.filter((m) => m.threadId === threadId);
    if (!folderId && q.get("includesent") !== "true") out = out.filter((m) => m.folderId !== ZOHO_FOLDER_IDS.sent);
  }
  if (q.get("includearchive") !== "true") out = out.filter((m) => !m.archived);
  const status = q.get("status");
  if (status === "unread") out = out.filter((m) => m.status === "0");
  if (status === "read") out = out.filter((m) => m.status === "1");
  const label = q.get("labelid");
  if (label) out = out.filter((m) => m.labelIds.includes(label));
  if (q.get("flaggedMails") === "true") out = out.filter((m) => m.flagid !== "flag_not_set");
  const asc = q.get("sortorder") === "true";
  out.sort((a, b) => (asc ? Number(a.receivedTime) - Number(b.receivedTime) : Number(b.receivedTime) - Number(a.receivedTime)));
  const start = Math.max(1, Number(q.get("start") ?? 1));
  const limit = Math.min(200, Math.max(1, Number(q.get("limit") ?? 10)));
  return out.slice(start - 1, start - 1 + limit);
}

// Applies an updatemessage body. Archived mail is left out unless isArchive is true, for the modes whose docs say so.
function updateMessages(box: FakeZohoMailbox, body: any): Response {
  const ids: string[] = (body.messageId ?? []).map(String);
  const threads: string[] = (body.threadId ?? []).map(String);
  const skipArchived = ["setFlag", "moveMessage", "applyLabel", "removeLabel"].includes(body.mode) && body.isArchive !== true;
  const targets = box.messages.filter((m) => (ids.includes(m.messageId) || (m.threadId && threads.includes(m.threadId))) && !(skipArchived && m.archived));
  for (const m of targets) {
    switch (body.mode) {
      case "markAsRead":
        m.status = "1";
        break;
      case "markAsUnread":
        m.status = "0";
        break;
      case "setFlag":
        m.flagid = String(body.flagid);
        break;
      case "archiveMails":
        m.archived = true;
        break;
      case "unArchiveMails":
        m.archived = false;
        break;
      case "moveMessage":
        if (!FOLDER_LIST.some((f) => f.folderId === String(body.destfolderId))) return fail(404, { errorCode: "INVALID_FOLDER" });
        m.folderId = String(body.destfolderId);
        break;
      case "applyLabel":
        m.labelIds = [...new Set([...m.labelIds, ...(body.labelId ?? []).map(String)])];
        break;
      case "removeLabel":
        m.labelIds = m.labelIds.filter((l) => !(body.labelId ?? []).map(String).includes(l));
        break;
      default:
        return fail(400, { moreInfo: `Unknown mode ${body.mode}` });
    }
  }
  return ok();
}

/** Builds a stored message from a POST /messages body, with its attachments taken from earlier uploads. */
function fromBody(box: FakeZohoMailbox, body: any, folder: ZohoFolderName): FakeZohoMsg | Response {
  const atts: FakeZohoAttachment[] = [];
  for (const a of body.attachments ?? []) {
    const up = zohoFake.uploads[a.storeName];
    if (!up || up.path !== a.attachmentPath) return fail(400, { moreInfo: "Invalid attachment" });
    atts.push({ attachmentId: nextId(), attachmentName: a.attachmentName ?? up.name, attachmentSize: up.bytes.length, data: btoa(String.fromCharCode(...up.bytes)) });
  }
  const headers: Record<string, string> = {};
  if (body.inReplyTo) headers["In-Reply-To"] = body.inReplyTo;
  if (body.refHeader) headers.References = body.refHeader;
  if (body.bccAddress) headers.Bcc = body.bccAddress;
  return zohoMessage({
    id: nextId(),
    folder,
    from: body.fromAddress ?? box.email,
    to: body.toAddress ?? "",
    cc: body.ccAddress,
    subject: body.subject ?? "",
    body: body.content ?? "",
    html: body.mailFormat === "html",
    date: new Date().toISOString(),
    read: true,
    attachments: atts,
    headers,
  });
}

const created = (m: FakeZohoMsg, body: any) => ok({ messageId: m.messageId, subject: m.subject, fromAddress: m.fromAddress, toAddress: body.toAddress ?? "", content: m.content, mailFormat: m.mailFormat, mailId: `<${m.messageId}@zohomail.test>`, ...(body.mode ? { mode: body.mode } : {}) });

async function mailApi(request: Request): Promise<Response> {
  const url = new URL(request.url);
  const rel = url.pathname.replace(/^\/api/, "");
  const email = mailboxOf(request);
  const text = request.method === "GET" || request.method === "DELETE" ? "" : request.headers.get("content-type") === "application/octet-stream" ? "" : await request.text();
  const raw = request.headers.get("content-type") === "application/octet-stream" ? new Uint8Array(await request.arrayBuffer()) : undefined;
  const body = text ? JSON.parse(text) : undefined;
  const box = zohoFake.mailboxes[email];
  const accountPath = box ? rel.replace(new RegExp(`^/accounts/${box.accountId}/?`), "") : rel;
  zohoFake.calls.push({ method: request.method, path: box && accountPath !== rel ? accountPath : rel, query: Object.fromEntries(url.searchParams), body: raw ? `<${raw.length} bytes>` : body, mailbox: email, kind: "mail" });
  if (!box || zohoFake.unauthorized.has(email)) return fail(401, { errorCode: "INVALID_OAUTHTOKEN" });
  const failure = zohoFake.failOnce.get(accountPath);
  if (failure) {
    zohoFake.failOnce.delete(accountPath);
    return HttpResponse.json({ status: { code: failure.status, description: "Invalid Input" }, data: { moreInfo: failure.detail } }, { status: failure.status, headers: { "retry-after": "0" } });
  }
  const throttle = zohoFake.throttleOnce.get(rel) ?? zohoFake.throttleOnce.get(accountPath);
  if (throttle) {
    zohoFake.throttleOnce.delete(rel);
    zohoFake.throttleOnce.delete(accountPath);
    if (throttle === "429") return HttpResponse.json({ status: { code: 429, description: "Too Many Requests" } }, { status: 429, headers: { "retry-after": "0" } });
    return fail(400, { moreInfo: "Request limit reached for this API" });
  }
  if (rel === "/tasks/me" || /^\/tasks\/me\/\d+$/.test(rel)) {
    const rows = zohoFake.taskRows[email] ??= [{ id: "123", title: "Example", status: "In Progress", project: { id: "456", name: "General" }, dueDate: "28/03/2018" }];
    const id = rel.split("/")[3];
    const trash = zohoFake.taskTrash[email] ??= [];
    const row = rows.find((x) => x.id === id);
    if (request.method === "GET") {
      // A trashed task still reads by id. The list holds one status at a time and is an empty object when nothing matches.
      const wanted = url.searchParams.get("status") === "completed";
      const shown = id ? [row ?? trash.find((x) => x.id === id)].filter(Boolean) : rows.filter((x) => (x.status === "Completed") === wanted);
      return ok(shown.length ? { tasks: shown, paging: {} } : {});
    }
    if (request.method === "POST" && !id) {
      const created = { id: nextId(), title: body.title, description: body.description, status: "In Progress", project: { id: "456", name: "General" } };
      rows.push(created); return ok(created);
    }
    if (request.method === "DELETE" && trash.some((x) => x.id === id)) return HttpResponse.json({ status: { code: 0, description: "ALREADY_IN_TRASH" }, data: {} });
    if (!row) return fail(404, { errorCode: "NOT_FOUND" });
    if (request.method === "PUT") { Object.assign(row, body, body.status ? { status: body.status === "completed" ? "Completed" : "In Progress" } : {}); return ok(row); }
    if (request.method === "DELETE") { trash.push(...rows.splice(rows.indexOf(row), 1)); return ok({ id }); }
  }
  if (rel === "/accounts" && request.method === "GET") {
    return ok([
      {
        type: "ZOHO_ACCOUNT",
        accountId: box.accountId,
        zuid: box.zuid,
        primaryEmailAddress: box.email,
        mailboxAddress: box.email,
        incomingUserName: box.email,
        displayName: "Fake Owner",
        emailAddress: [
          { mailId: box.email, isPrimary: true, isAlias: false, isConfirmed: true },
          { mailId: `alias-${box.email}`, isPrimary: false, isAlias: true, isConfirmed: true },
        ],
        enabled: true,
        status: true,
      },
    ]);
  }
  if (accountPath === "" && request.method === "GET") {
    return ok({ sendMailDetails: [
      { fromAddress: box.email, displayName: "Owner", status: true, validated: true, server: "private.test" },
      { fromAddress: `alias-${box.email}`, status: false, validated: false, validationRequired: true },
    ] });
  }
  if (accountPath === rel) return fail(404, { errorCode: "INVALID_ACCOUNT" });
  const p = accountPath;
  const msgs = box.messages;
  const inFolder = (f: string, id: string) => msgs.find((m) => m.folderId === f && m.messageId === id);
  let m: RegExpExecArray | null;

  if (p === "folders" && request.method === "GET") return ok(FOLDER_LIST);
  if (p === "labels") {
    if (request.method === "POST") {
      if (!body?.displayName) return fail(400, { moreInfo: "displayName is mandatory" });
      const label = { labelId: nextId(), displayName: body.displayName, color: body.color ?? "#ffd700" };
      box.labels.push(label);
      return ok({ ...label, sequence: box.labels.length, tagId: label.labelId }, 201);
    }
    return ok(box.labels.map((l, i) => ({ ...l, sequence: i + 1, tagId: l.labelId })));
  }
  if (p === "messages/view" && request.method === "GET") return ok(view(box, url.searchParams).map(summaryItem(url.searchParams)));
  if (p === "messages/search" && request.method === "GET") {
    const hits = search(box, url.searchParams.get("searchKey") ?? "");
    if (!hits) return fail(400, { moreInfo: "Invalid search query" });
    return ok(hits.slice(0, Math.min(200, Number(url.searchParams.get("limit") ?? 10))).map(summaryItem(url.searchParams)));
  }
  if (p === "updatemessage" && request.method === "PUT") return updateMessages(box, body ?? {});
  if (p === "messages/attachments" && request.method === "POST") {
    const n = nextId();
    const name = url.searchParams.get("fileName") ?? "file";
    zohoFake.uploads[`store${n}`] = { name, bytes: raw ?? new Uint8Array(), path: `/Mail/upload/${n}` };
    return ok({ storeName: `store${n}`, attachmentPath: `/Mail/upload/${n}`, attachmentName: name });
  }
  if (p === "messages" && request.method === "POST") {
    if (!body?.fromAddress || (!body.toAddress && body.mode !== "draft")) return fail(400, { moreInfo: "Mandatory field missing" });
    if (body.mode === "draft") {
      const d = fromBody(box, body, "drafts");
      if (d instanceof Response) return d;
      msgs.push(d);
      return created(d, body);
    }
    if (zohoFake.failSend) {
      const status = zohoFake.failSend;
      zohoFake.failSend = 0;
      return fail(status, { moreInfo: "Send failed" });
    }
    const s = fromBody(box, body, "sent");
    if (s instanceof Response) return s;
    zohoFake.sent.push(body);
    msgs.push(s);
    // Mail to oneself arrives in the Inbox as a separate message with its own id and, as live, no threadId.
    if (String(body.toAddress).toLowerCase().split(",").map(bare).includes(box.email.toLowerCase())) msgs.push({ ...s, messageId: nextId(), folderId: ZOHO_FOLDER_IDS.inbox, status: "0" });
    return zohoFake.sendResponse ? ok(zohoFake.sendResponse) : created(s, body);
  }
  if ((m = /^messages\/(\d+)$/.exec(p))) {
    if (request.method === "PUT") return fail(404, { errorCode: "INVALID_INPUT" });
    if (request.method !== "POST") return fail(404, { errorCode: "INVALID_INPUT" });
    const orig = msgs.find((x) => x.messageId === m![1]);
    if (!body?.action) return fail(400, { moreInfo: "Value not found for key action" });
    if (!orig) return fail(404, { errorCode: "INVALID_MESSAGE" });
    if (body.action === "forward") return fail(500, { moreInfo: "An internal error occurred" });
    if (body.action !== "reply" && body.action !== "replyall") return fail(400, { moreInfo: "zoho\\-inputstream Input does not match the given pattern" });
    if (body.mode !== "draft") return fail(400, { moreInfo: "Only drafts in this fake" });
    orig.threadId ??= nextId();
    const d = fromBody(box, { ...body, subject: `Re: ${orig.subject}` }, "drafts");
    if (d instanceof Response) return d;
    d.threadId = orig.threadId;
    d.headers["In-Reply-To"] = `<${orig.messageId}@zohomail.test>`;
    d.headers.References = `<${orig.messageId}@zohomail.test>`;
    msgs.push(d);
    return ok({ messageId: d.messageId, action: body.action, mode: "draft", fromAddress: d.fromAddress, toAddress: body.toAddress ?? "", content: d.content, mailId: `<${d.messageId}@zohomail.test>` });
  }
  if ((m = /^messages\/(\d+)\/details$/.exec(p))) return fail(404, { errorCode: "INVALID_MESSAGE_ID" });
  if ((m = /^messages\/(\d+)\/originalmessage$/.exec(p))) {
    const msg = msgs.find((x) => x.messageId === m![1]);
    if (!msg) return fail(404, { errorCode: "INVALID_MESSAGE_ID" });
    return ok({ messageId: Number(msg.messageId), content: `From: ${msg.fromAddress}\r\nSubject: ${msg.subject}\r\nX-Mailer: Zoho Mail\r\nUser-Agent: Zoho Mail\r\n\r\n${msg.content}` });
  }
  if ((m = /^folders\/(\d+)\/messages\/(\d+)(?:\/(details|content|header|attachmentinfo|attachments\/(\d+)))?$/.exec(p))) {
    const msg = inFolder(m[1], m[2]);
    if (!msg) return fail(404, { errorCode: "INVALID_MESSAGE_ID" });
    const what = m[3];
    if (!what && request.method === "DELETE") {
      if (zohoFake.failDelete) return fail(500, { moreInfo: "Delete failed" });
      msgs.splice(msgs.indexOf(msg), 1);
      return ok({ cId: 1 });
    }
    if (request.method !== "GET") return fail(404, { errorCode: "INVALID_INPUT" });
    if (what === "details") return ok(listItem(msg));
    // Quoted blocks come only with includeBlockContent.
    if (what === "content") return ok({ messageId: Number(msg.messageId), content: url.searchParams.get("includeBlockContent") === "true" ? msg.content : msg.content.replace(/<blockquote[\s\S]*<\/blockquote>/gi, "") });
    if (what === "header") {
      const h: Record<string, string[]> = { From: [msg.fromAddress], To: [msg.toAddress], Subject: [msg.subject], "Message-ID": [`<${msg.messageId}@zohomail.test>`] };
      for (const [k, v] of Object.entries(msg.headers)) h[k] = [v];
      // The answer is one block of text unless raw=false asks for it by name.
      if (url.searchParams.get("raw") !== "false") return ok({ headerContent: Object.entries(h).flatMap(([k, list]) => list.map((v) => `${k}: ${v}\r\n`)).join(""), messageId: Number(msg.messageId) });
      return ok({ headerContent: h, messageId: Number(msg.messageId) });
    }
    if (what === "attachmentinfo") {
      const listed = msg.attachments.map(({ data: _d, ...a }) => a);
      return ok({ attachments: listed.filter((a) => !a.cid), ...(url.searchParams.get("includeInline") === "true" ? { inline: listed.filter((a) => a.cid) } : {}), messageId: msg.messageId });
    }
    if (what?.startsWith("attachments/")) {
      const att = msg.attachments.find((a) => a.attachmentId === m![4]);
      if (!att) return fail(404, { errorCode: "INVALID_ATTACHMENT" });
      const bytes = Uint8Array.from(atob(att.data), (c) => c.charCodeAt(0));
      return new HttpResponse(bytes, { headers: { "content-type": "application/octet-stream" } });
    }
  }
  return fail(404, { errorCode: `unhandled ${p}` });
}

const tokenAnswer = (body: Record<string, unknown>, status = 200) => HttpResponse.json(body, { status });

async function revoke(request: Request, at: "token/revoke" | "revoke/token") {
  const url = new URL(request.url);
  const text = await request.text();
  const token = new URLSearchParams(text).get("token") ?? url.searchParams.get("token") ?? "";
  zohoFake.calls.push({ method: "POST", path: `oauth/v2/${at}`, query: {}, body: undefined, mailbox: token.replace(/^zrt-/, ""), kind: "revoke" });
  if (zohoFake.revokeAt !== at) return tokenAnswer({ error: "invalid_request" }, 400);
  zohoFake.revoked.push(token);
  return tokenAnswer({ status: "success" });
}

const handlers = [
  http.post(/^https:\/\/calendar\.zoho\.com(?:\.au)?\/api\/v2\/calendars\/[^/]+\/events\/[^/]+\/(?:accept|decline|tentativelyAccept)$/, ({ request }) => {
    const url = new URL(request.url), mailbox = mailboxOf(request as unknown as Request);
    const path = url.pathname.slice("/api/v2".length);
    zohoFake.serviceCalls.push({ host: url.host, path, mailbox });
    if (!zohoFake.mailboxes[mailbox]) return fail(401, { errorCode: "INVALID_OAUTHTOKEN" });
    const parts = path.split("/"), eventId = decodeURIComponent(parts[4]);
    const found = zohoFake.calendarEvents[mailbox]?.find((item) => item.uid === eventId);
    if (!found) return fail(404, { errorCode: "NOT_FOUND" });
    const response = parts[5] === "accept" ? "ACCEPTED" : parts[5] === "decline" ? "DECLINED" : "TENTATIVE";
    found.rsvp = response;
    return HttpResponse.json({ uid: eventId, status: "success", attendees: [{ email: mailbox, status: response }] });
  }),
  http.all(/^https:\/\/www\.zohoapis\.(com|com\.au|eu|in|ca|sa|ae|jp)\/workdrive\/api\/v1\/.+$/, async ({ request }) => {
    const url = new URL(request.url);
    const mailbox = mailboxOf(request as unknown as Request);
    const path = url.pathname.slice("/workdrive/api/v1".length);
    zohoFake.serviceCalls.push({ host: url.host, path, mailbox });
    const box = zohoFake.mailboxes[mailbox];
    if (!box || request.headers.get("accept") !== "application/vnd.api+json") return fail(401, { errorCode: "INVALID_REQUEST" });
    const files = zohoFake.workdriveFiles[mailbox] ??= [zohoResource(box.zuid, "doc", { name: "Document" })];
    const libraryOf = (parent: unknown) => files.find(f => f.id === parent)?.attributes.library_id ?? "space";
    const fileMatch = /^\/files\/([A-Za-z0-9_-]+)$/.exec(path);
    // "folder" is a folder that exists without being listed among the files.
    if (fileMatch && request.method === "GET") {
      if (zohoFake.workdriveDown.has(fileMatch[1])) return fail(500, { errorCode: "INTERNAL_ERROR" });
      const found = [...files, zohoResource(box.zuid, "folder", { name: "Folder", type: "folder" }), zohoPrivateSpace(box.zuid)].find(f => f.id === fileMatch[1]);
      return found ? HttpResponse.json({ data: found }) : fail(404, { errorCode: "NOT_FOUND" });
    }
    if (fileMatch && request.method === "PATCH") {
      const data = await request.json() as any;
      const target = files.find(f => f.id === fileMatch[1]);
      if (!target) return fail(404, { errorCode: "NOT_FOUND" });
      const changes = data.data.attributes;
      Object.assign(target.attributes, changes, changes.parent_id ? { library_id: libraryOf(changes.parent_id) } : {});
      return HttpResponse.json({ data: [target] });
    }
    if (path === "/files" && request.method === "POST") {
      const data = await request.json() as any;
      const created = zohoResource(box.zuid, `folder${++zohoFake.seq}`, { ...data.data.attributes, type: "folder", library_id: libraryOf(data.data.attributes.parent_id) });
      files.push(created); return HttpResponse.json({ data: [created] });
    }
    if (path === "/upload" && request.method === "POST") {
      const form = await request.formData();
      const parent = String(form.get("parent_id"));
      const created = zohoResource(box.zuid, `upload${++zohoFake.seq}`, { name: decodeURIComponent(String(form.get("filename"))), parent_id: parent, library_id: libraryOf(parent) });
      files.push(created); return HttpResponse.json({ data: [{ attributes: { resource_id: created.id } }] });
    }
    if (path === "/permissions" && request.method === "POST") {
      const data = await request.json() as any;
      return HttpResponse.json({ data: [{ id: `permission${++zohoFake.seq}`, type: "permissions", attributes: data.data.attributes }] });
    }
    const sharesMatch = /^\/files\/([A-Za-z0-9_-]+)\/permissions$/.exec(path);
    if (sharesMatch) return HttpResponse.json({ data: (zohoFake.workdriveShares[sharesMatch[1]] ?? (sharesMatch[1] === "space" ? [{ share_to: String(box.zuid), role_id: 0, shared_type: "zz", is_expired: false }] : [])).map((attributes, i) => ({ type: "permissions", id: `share${i}`, attributes })) });
    const linksMatch = /^\/files\/([A-Za-z0-9_-]+)\/links$/.exec(path);
    if (linksMatch) return HttpResponse.json({ data: (zohoFake.workdriveLinks[linksMatch[1]] ?? []).map((attributes, i) => ({ type: "links", id: `link${i}`, attributes })) });
    if (path === `/users/${box.zuid}/teams`) return HttpResponse.json({ data: [{ id: "work", type: "teams", attributes: {} }] });
    if (path === "/teams/work/currentuser") return HttpResponse.json({ data: { id: "member", type: "users", attributes: {} } });
    if (path === "/users/member/privatespace") return HttpResponse.json({ data: { id: "space", type: "privatespace", attributes: {} } });
    if (path === "/teams/work/records") return HttpResponse.json({ data: files.filter(f => Number((f.attributes as any).status) !== 51) });
    if (path === "/privatespace/space/files" || path === "/files/folder/files") return HttpResponse.json({ data: files.filter(f => Number((f.attributes as any).status) !== 51) });
    return fail(404, { errorCode: "NOT_FOUND" });
  }),
  http.get(/^https:\/\/download\.zoho\.(com|com\.au|eu|in|jp)\/v1\/workdrive\/download\/.+$/, () => new HttpResponse("hello", { headers: { "content-type": "text/plain" } })),
  http.all(/^https:\/\/(calendar|contacts)\.zoho\.com(\.au)?\/api\/v1\/.+$/, async ({ request }) => {
    const url = new URL(request.url);
    const mailbox = mailboxOf(request as unknown as Request);
    const path = url.pathname.slice("/api/v1".length);
    zohoFake.serviceCalls.push({ host: url.host, path, mailbox });
    if (!zohoFake.mailboxes[mailbox]) return fail(401, { errorCode: "INVALID_OAUTHTOKEN" });
    if (zohoFake.rejectServiceTokenOnce) {
      zohoFake.rejectServiceTokenOnce = false;
      return HttpResponse.json({ errorCode: "INVALID_OAUTHTOKEN" });
    }
    if (zohoFake.serviceError) return HttpResponse.json({ errors: [{ code: "FAIL", params: "private-value" }], contacts: [] });
    if (url.host.startsWith("calendar.")) {
      if (path === "/calendars") return HttpResponse.json({ calendars: [{ uid: "main", name: "Main", timezone: "Australia/Brisbane", isdefault: true }] });
      if (path === "/calendars/freebusy") return HttpResponse.json({ freebusy: zohoFake.freeBusy[mailbox] ?? [] });
      const events = zohoFake.calendarEvents[mailbox] ??= [{ uid: "event1", etag: "1", title: "Example", isallday: false, dateandtime: { start: "20261213T100000+1000", end: "20261213T110000+1000", timezone: "Australia/Brisbane" } }];
      if (path === "/calendars/main/events" && request.method === "POST") {
        const data = JSON.parse(url.searchParams.get("eventdata") ?? "{}");
        const created = { ...data, uid: `newevent${++zohoFake.seq}`, etag: "1" }; events.push(created);
        return HttpResponse.json({ events: [created] });
      }
      if (path === "/calendars/main/events" && request.method === "GET") return HttpResponse.json({ events: events.length ? events : [{ message: "No events found." }] });
      const match = /^\/calendars\/main\/events\/([^/]+)$/.exec(path);
      if (match) {
        const data = JSON.parse(url.searchParams.get("eventdata") ?? "{}");
        // Occurrences share the uid of their series. A change that names no recurrenceid reaches all of them.
        const reached = events.filter(e => e.uid === match[1] && (!data.recurrenceid || e.recurrenceid === data.recurrenceid));
        const found = reached[0];
        if (!found) return fail(404, { errorCode: "NOT_FOUND" });
        if (request.method === "PATCH") { for (const e of reached) Object.assign(e, data); return HttpResponse.json({ events: [found] }); }
        if (request.method === "DELETE") { for (const e of reached) events.splice(events.indexOf(e), 1); return HttpResponse.json({ events: [{ ...found, estatus: "deleted" }] }); }
        return HttpResponse.json({ events: [found] });
      }
    } else {
      const contacts = zohoFake.contactRows[mailbox] ??= [{ contact_id: "123", first_name: "Sam" }];
      if (path === "/accounts/self/contacts" && request.method === "POST") {
        if (url.searchParams.get("source") !== "postie") return HttpResponse.json({ status_code: 500, errors: [{ code: "SOURCE_REQUIRED" }] });
        const body = await request.json() as any;
        const created = { gender: "N", updated_time: -1, ...body.contacts[0], contact_id: nextId(), is_writable: true }; contacts.push(created);
        return HttpResponse.json({ contacts: { contact_id: created.contact_id } });
      }
      if (path === "/accounts/self/contacts") return contacts.length ? HttpResponse.json({ contacts }) : nothingFound("contacts");
      const match = /^\/accounts\/self\/contacts\/(\d+)$/.exec(path);
      if (match) {
        const found = contacts.find(c => c.contact_id === match[1]);
        if (!found) return request.method === "GET" ? nothingFound("contacts") : fail(404, { errorCode: "NOT_FOUND" });
        if (request.method === "DELETE") { contacts.splice(contacts.indexOf(found), 1); return HttpResponse.json({ status_code: 204 }); }
        if (request.method === "PUT") {
          const body = await request.json() as { contacts?: Record<string, unknown> };
          if (!body.contacts || Array.isArray(body.contacts) || !Object.keys(body.contacts).some(k => ["first_name", "last_name", "emails"].includes(k))) return HttpResponse.json({ status_code: 500, errors: [{ code: "INVALID" }] });
          for (const key of ["first_name", "last_name", "company", "notes", "emails", "phones"]) delete found[key];
          Object.assign(found, body.contacts);
          return HttpResponse.json({ status_code: 200, contacts: { contact_id: found.contact_id } });
        }
        return HttpResponse.json({ contacts: found });
      }
      if (path === "/accounts/self/categories") {
        const categories = zohoFake.categoryRows[mailbox] ?? [{ category_id: "1", category_name: "Work" }];
        return categories.length ? HttpResponse.json({ categories }) : nothingFound("categories");
      }
    }
    return fail(404, { errorCode: "NOT_FOUND" });
  }),
  http.post(`${ZOHO_ACCOUNTS}/oauth/v2/token`, async ({ request }) => {
    const form = Object.fromEntries(new URLSearchParams(await request.text()).entries()) as Record<string, string>;
    zohoFake.tokenForms.push(form);
    if (zohoFake.tokenLimited) {
      zohoFake.tokenLimited = false;
      return tokenAnswer({ error: "Access Denied", error_description: "You have made too many requests continuously. Please try again after some time." }, 400);
    }
    // Zoho answers a refused token request with HTTP 200 and an error field.
    if (form.client_id !== ZOHO_CLIENT_ID || form.client_secret !== ZOHO_CLIENT_SECRET) return tokenAnswer({ error: "invalid_client" });
    if (form.grant_type === "refresh_token") {
      const rt = form.refresh_token ?? "";
      zohoFake.calls.push({ method: "POST", path: "oauth/v2/token", query: {}, body: undefined, mailbox: rt.replace(/^zrt-/, ""), kind: "token" });
      if (zohoFake.invalidCode.has(rt) || !rt.startsWith("zrt-")) return tokenAnswer({ error: "invalid_code" });
      return tokenAnswer({ access_token: `zat-${rt}`, scope: "ZohoMail.messages.ALL ZohoMail.accounts.READ", api_domain: "https://www.zohoapis.test", token_type: "Bearer", expires_in: 3600 });
    }
    if (form.grant_type !== "authorization_code") return tokenAnswer({ error: "unsupported_grant_type" });
    const c = zohoFake.codes[form.code ?? ""];
    if (!c) return tokenAnswer({ error: "invalid_code" });
    const box = zohoFake.mailbox(c.email);
    box.zuid = c.zuid;
    const refresh = c.refresh ?? `zrt-${c.email}`;
    return tokenAnswer({ access_token: `zat-${refresh}`, refresh_token: refresh, scope: c.scope, api_domain: "https://www.zohoapis.test", token_type: "Bearer", expires_in: 3600 });
  }),
  http.post(`${ZOHO_ACCOUNTS}/oauth/v2/token/revoke`, ({ request }) => revoke(request as unknown as Request, "token/revoke")),
  http.post(`${ZOHO_ACCOUNTS}/oauth/v2/revoke/token`, ({ request }) => revoke(request as unknown as Request, "revoke/token")),
  http.all(/^https:\/\/zohomail\.test\/api\/.*$/, ({ request }) => mailApi(request as unknown as Request)),
];

useHandlers(...handlers);
