// Zoho Mail versions of the mail tools. Each is wired to its row in src/tools.ts as `zoho`. Whether a tool may run is decided in hub.ts.
// Ids: Zoho reads a message only through its folder, so a message id here is "<folderId>_<messageId>". A thread id is Zoho's
// threadId, or "m<folderId>_<messageId>" for a message that is in no conversation. A draft id is a message id in Drafts.
// Labels are Zoho labels; INBOX, UNREAD and STARRED map to the folder, read state and flag. Archive is Zoho's archive action.
// Zoho cannot change, send or forward an existing draft, so update_draft and send_draft rebuild it and forward_draft quotes the original.
import { toB64 } from "./crypto";
import { type Terms, labelKey, noLabel, parseQuery, recipient } from "./outlook-tools";
import { MAX_ATTACHMENT_BYTES, type Mailbox, ToolError, allRead, headerEntries, htmlToText, mailboxes, ownerEntry, refuseState, replyTarget, untrusted } from "./tool-common";
import type { ToolCtx } from "./tools";
import type { ZohoFolders } from "./zoho";
import { SEND_UNCONFIRMED, type ZohoBinary, type ZohoClient, ZohoError } from "./zoho-client";

const HOUR = 3_600_000;

// The fields of a Zoho list, search or details item that these tools use. Zoho sends most of them as strings, some as numbers.
type ZMsg = {
  messageId: string | number;
  folderId: string | number;
  threadId?: string | number;
  subject?: string;
  summary?: string;
  sender?: string;
  fromAddress?: string;
  toAddress?: string;
  ccAddress?: string;
  receivedTime?: string | number;
  sentDateInGMT?: string | number;
  status?: string | number;
  flagid?: string | number;
  hasAttachment?: string | number | boolean;
  threadCount?: string | number;
};
type Ref = { folderId: string; messageId: string };
type AttInfo = { attachmentId?: string | number; attachmentName?: string; attachmentSize?: number | string };
type Upload = { storeName: string; attachmentPath: string; attachmentName: string };

const enc = encodeURIComponent;
const str = (v: unknown) => (v === undefined || v === null ? "" : String(v));
const arr = <T>(v: unknown): T[] => (Array.isArray(v) ? (v as T[]) : []);

// The handlers here run only for Zoho accounts, where hub.ts sets ctx.zoho.
const zoho = (ctx: ToolCtx): ZohoClient => {
  const z = (ctx as ToolCtx & { zoho?: ZohoClient }).zoho;
  if (!z) throw new ToolError("This tool needs a Zoho account");
  return z;
};

// ---- ids

const DIGITS = /^\d{1,30}$/;
const refOf = (m: ZMsg): Ref => ({ folderId: str(m.folderId), messageId: str(m.messageId) });
const idOf = (r: Ref) => `${r.folderId}_${r.messageId}`;
const hasThread = (m: ZMsg) => DIGITS.test(str(m.threadId)) && str(m.threadId) !== "0";
const threadOf = (m: ZMsg) => (hasThread(m) ? str(m.threadId) : `m${idOf(refOf(m))}`);

function parseRef(id: string, what: string): Ref {
  const m = /^(\d{1,30})_(\d{1,30})$/.exec(id);
  if (!m) throw new ToolError(`Not a Zoho ${what}: ${id}`);
  return { folderId: m[1], messageId: m[2] };
}

function parseThread(id: string): { threadId: string } | { ref: Ref } {
  if (DIGITS.test(id)) return { threadId: id };
  if (id.startsWith("m")) return { ref: parseRef(id.slice(1), "thread id") };
  throw new ToolError(`Not a Zoho thread id: ${id}`);
}

const path = (r: Ref, suffix = "") => `folders/${enc(r.folderId)}/messages/${enc(r.messageId)}${suffix ? `/${suffix}` : ""}`;
const is404 = (e: unknown) => e instanceof ZohoError && e.status === 404;

type ReadBudget = { left: number };
function takeRead(budget?: ReadBudget) {
  if (budget && budget.left-- <= 0) throw new ToolError("This conversation exceeds the Zoho request limit. No message content was read.");
}

/**
 * A folder-scoped read of one message. A 404 usually means it moved, so the other system folders are tried in turn,
 * one call each, before it is reported missing. Returns the message's ref in the folder where it was found.
 */
async function locate<T>(z: ZohoClient, r: Ref, suffix: string, budget?: ReadBudget): Promise<{ ref: Ref; data: T }> {
  const f = z.folders;
  const order = [r.folderId, f.inbox, f.archive, f.trash, f.sent, f.drafts, f.spam].filter((x, i, all): x is string => !!x && all.indexOf(x) === i);
  for (const folderId of order) {
    const ref = { folderId, messageId: r.messageId };
    try {
      takeRead(budget);
      return { ref, data: await z.request<T>("mail", "GET", path(ref, suffix), budget ? { retryOnThrottle: false } : {}) };
    } catch (e) {
      if (!is404(e)) throw e;
    }
  }
  throw new ToolError("Message not found.");
}

// ---- message fields

const decodeEntities = (t: string) => t.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, "&");

/** Zoho address fields come HTML-escaped, as `"Name"&lt;a@b&gt;`, and as "Not Provided" when empty. */
function addrList(raw: unknown): Mailbox[] {
  const text = decodeEntities(str(raw)).trim();
  return /^not provided$/i.test(text) ? [] : mailboxes(text);
}

const fmt = (a: { name: string; address: string }) => (a.name && a.name.toLowerCase() !== a.address.toLowerCase() ? `${a.name} <${a.address}>` : a.address);
const fmtList = (raw: unknown) => addrList(raw).map((a) => (a.address ? fmt({ name: a.name.replace(/^"|"$/g, "").trim(), address: a.address }) : a.text)).join(", ");
const fromOf = (m: ZMsg) => fmt({ name: decodeEntities(str(m.sender)).trim(), address: str(m.fromAddress).trim() });
// Messages without a time sort first, so "newest" is never one of them by accident.
const when = (m: ZMsg) => Number(str(m.receivedTime) || str(m.sentDateInGMT)) || 0;
const isoOf = (t: number) => (t ? new Date(t).toISOString() : "");
// Zoho's docs show status as "read" or "unread"; the live API sent one character, where "0" is taken as unread.
const isUnread = (m: ZMsg) => ["0", "unread"].includes(str(m.status).toLowerCase());
const isFlagged = (m: ZMsg) => !["", "0", "flag_not_set"].includes(str(m.flagid).toLowerCase());
const hasAttachment = (m: ZMsg) => !["", "0", "false"].includes(str(m.hasAttachment).toLowerCase());

/** Gmail style label names for a message, from its folder and its read and flag state. */
function labelsOf(m: ZMsg, f: ZohoFolders): string[] {
  const out: string[] = [];
  const folder = str(m.folderId);
  if (folder === f.inbox) out.push("INBOX");
  else if (folder === f.spam) out.push("SPAM");
  else if (folder === f.trash) out.push("TRASH");
  else if (folder === f.sent) out.push("SENT");
  else if (folder === f.drafts) out.push("DRAFT");
  if (isUnread(m)) out.push("UNREAD");
  if (isFlagged(m)) out.push("STARRED");
  return out;
}

// The tag name must end there, so an address such as <a.jones@example.test> in plain text is not taken for a tag.
// The ">" is looked for once, after the first tag name, as a search from every name would take quadratic time.
const looksHtml = (t: string) => {
  const tag = t.search(/<(html|body|div|p|br|span|table|a|b|i|font|blockquote)(?=[\s/>])/i);
  return tag >= 0 && t.includes(">", tag);
};

const asText = (content: string) => (looksHtml(content) ? htmlToText(content) : content).trim();

/** Same control character check as checkValue in mime.ts, for values that Zoho turns into headers. */
function plain(name: string, value: string): string {
  if (/[\x00-\x1f\x7f]/.test(value)) throw new ToolError(`${name} contains a control character`);
  return value;
}

/** Validates each address with the same rules as mime.ts and joins the bare addresses as Zoho wants them. */
const zAddrs = (list: string[]) => list.map((x) => recipient(x).emailAddress?.address ?? "").join(",");

// ---- reading

const THREAD_MAX = 100;
// Zoho allows 30 calls a minute, so a few at a time is plenty.
const PARALLEL = 4;

async function mapInBatches<T, R>(items: T[], fn: (item: T) => Promise<R>): Promise<R[]> {
  const out: R[] = [];
  for (let i = 0; i < items.length; i += PARALLEL) out.push(...(await Promise.all(items.slice(i, i + PARALLEL).map(fn))));
  return out;
}

/**
 * The messages of a thread, oldest first, and the thread's id (a single message's id names the folder it was found in).
 * `folderId` limits a conversation to one folder. Throws rather than act on part of a long conversation.
 */
async function threadMessages(z: ZohoClient, id: string, folderId?: string, budget?: ReadBudget): Promise<{ id: string; msgs: ZMsg[] }> {
  const t = parseThread(id);
  if ("ref" in t) {
    const { ref, data } = await locate<ZMsg>(z, t.ref, "details", budget);
    const m = { ...data, folderId: ref.folderId, messageId: ref.messageId };
    return { id: threadOf(m), msgs: folderId && ref.folderId !== folderId ? [] : [m] };
  }
  // Archived and sent mail are left out of a listing unless asked for.
  const query = { threadId: t.threadId, folderId, includearchive: true, includesent: true, includeto: true, sortorder: true, limit: THREAD_MAX + 1 };
  takeRead(budget);
  const list = arr<ZMsg>(await z.request("mail", "GET", "messages/view", { query, ...(budget ? { retryOnThrottle: false } : {}) }));
  if (list.length > THREAD_MAX) throw new ToolError(`This conversation has more than ${THREAD_MAX} messages, which is more than these tools handle.`);
  return { id, msgs: list.filter((m) => DIGITS.test(str(m.folderId)) && DIGITS.test(str(m.messageId))).sort((a, b) => when(a) - when(b)) };
}

/** A message's content. Zoho leaves quoted blocks out unless asked for them. */
const contentOf = async (z: ZohoClient, r: Ref, opts: { retryOnThrottle?: boolean } = {}) =>
  str((await z.request<{ content?: string }>("mail", "GET", path(r, "content"), { query: { includeBlockContent: true }, ...opts })).content);

async function attachmentList(z: ZohoClient, r: Ref, budget?: ReadBudget): Promise<AttInfo[]> {
  takeRead(budget);
  const info = await z.request<{ attachments?: AttInfo[] }>("mail", "GET", path(r, "attachmentinfo"), budget ? { retryOnThrottle: false } : {});
  return arr<AttInfo>(info.attachments);
}

export async function getThread(ctx: ToolCtx, a: { thread_id: string; max_body_chars: number }) {
  const z = zoho(ctx);
  // Reserve room for a token lookup, a 401 refresh and the repeated first call.
  const budget: ReadBudget = { left: Math.max(0, Math.min(27, ctx.callBudget ?? 27)) };
  const { id, msgs } = await threadMessages(z, a.thread_id, undefined, budget);
  if (!msgs.length) throw new ToolError("Thread not found.");
  const needed = msgs.length + msgs.filter(hasAttachment).length;
  if (needed > budget.left) throw new ToolError("This conversation exceeds the Zoho request limit. No message content was read.");
  return {
    account: ctx.alias,
    thread_id: id,
    messages: await mapInBatches(msgs, async (m) => {
      const r = refOf(m);
      takeRead(budget);
      const text = asText(await contentOf(z, r, { retryOnThrottle: false }));
      const atts = hasAttachment(m)
        ? (await attachmentList(z, r, budget)).map((x) => ({ attachment_id: str(x.attachmentId), filename: str(x.attachmentName), mime_type: "", size: Number(x.attachmentSize) || 0 }))
        : [];
      return {
        message_id: idOf(r),
        // Reading Message-ID costs a header call per message against Zoho's 30 a minute, so it is left out.
        rfc_message_id: "",
        from: fromOf(m),
        to: fmtList(m.toAddress),
        cc: fmtList(m.ccAddress),
        subject: str(m.subject),
        date: isoOf(when(m)),
        labels: labelsOf(m, z.folders),
        attachments: atts,
        body: untrusted(ctx.alias, idOf(r), text.length > a.max_body_chars ? `${text.slice(0, a.max_body_chars)}\n[truncated, ${text.length} chars total]` : text),
      };
    }),
  };
}

export async function getAttachment(ctx: ToolCtx, a: { message_id: string; attachment_id: string; as_text: boolean }) {
  const z = zoho(ctx);
  // Size first, so a large attachment is refused before its bytes are downloaded.
  const { ref, data } = await locate<{ attachments?: AttInfo[] }>(z, parseRef(a.message_id, "message id"), "attachmentinfo");
  const att = arr<AttInfo>(data.attachments).find((x) => str(x.attachmentId) === a.attachment_id);
  if (!att) throw new ToolError("Attachment not found.");
  const size = Number(att.attachmentSize);
  if (!Number.isFinite(size)) throw new ToolError("Zoho did not say how large this attachment is, so it was not fetched.");
  if (size > MAX_ATTACHMENT_BYTES) throw new ToolError(`Attachment is ${size} bytes, over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
  const got = await z.request<ZohoBinary>("mail", "GET", path(ref, `attachments/${enc(a.attachment_id)}`), { binary: true });
  const bytes = new Uint8Array(got.bytes);
  if (bytes.length > MAX_ATTACHMENT_BYTES) throw new ToolError(`Attachment is over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
  return a.as_text
    ? { account: ctx.alias, size: bytes.length, text: untrusted(ctx.alias, a.attachment_id, new TextDecoder().decode(bytes)) }
    : { account: ctx.alias, size: bytes.length, encoding: "base64", data: toB64(bytes) };
}

// ---- search

// Gmail `in:` values (as parseQuery names them) and the Zoho system folder each one means, with its name for `in:`.
const IN_FOLDER: Record<string, { key: keyof ZohoFolders; name: string }> = {
  inbox: { key: "inbox", name: "Inbox" },
  sentitems: { key: "sent", name: "Sent" },
  drafts: { key: "drafts", name: "Drafts" },
  junkemail: { key: "spam", name: "Spam" },
  deleteditems: { key: "trash", name: "Trash" },
  archive: { key: "archive", name: "Archive" },
};
// Gmail operators and the Zoho search field for each. Anything without one is free text, which Zoho takes only as entire:.
const FIELD: Record<string, string> = { from: "sender", to: "to", cc: "cc", subject: "subject" };
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const dmy = (t: number) => {
  const d = new Date(t);
  return `${String(d.getUTCDate()).padStart(2, "0")}-${MONTHS[d.getUTCMonth()]}-${d.getUTCFullYear()}`;
};

/** Turns the terms parseQuery leaves for the provider into Zoho search terms, to be joined with "::" (all must match). */
function zohoTerms(terms: Terms[]): string[] {
  return terms.flatMap((term) => {
    // Zoho accepted :or: but matched nothing where it should have, so OR is refused rather than answered wrongly.
    if ("any" in term) throw new ToolError("OR searches are not available for Zoho accounts. Search for each part on its own.");
    if (term.not) throw new ToolError(`Excluding words is not available for Zoho accounts${"text" in term ? `: -${term.raw}` : ""}. Leave it out and search again.`);
    if ("all" in term) return zohoTerms(term.all);
    if (term.field === "has") return "has:attachment";
    if (term.field && !Object.hasOwn(FIELD, term.field)) throw new ToolError(`${term.field}:${term.text} is not available for Zoho accounts. Leave it out and search again.`);
    // Zoho's own names for its fields work too.
    const own = term.field ? null : /^(sender|entire):(.+)$/is.exec(term.text);
    const field = own ? own[1].toLowerCase() : term.field ? FIELD[term.field] : "entire";
    const val = own ? own[2] : term.text;
    if (val.includes("::") || /[\x00-\x1f\x7f]/.test(val)) throw new ToolError(`Not a search term Zoho accepts: ${term.raw}`);
    return `${field}:${/\s/.test(val) ? `"${val}"` : val}`;
  });
}

type Label = { labelId?: string | number; displayName?: string };

async function labels(z: ZohoClient): Promise<Label[]> {
  return arr<Label>(await z.request("mail", "GET", "labels"));
}

/** Maps label names or ids to Zoho label ids, ignoring case. An unknown name throws, as in Gmail. */
async function labelIds(z: ZohoClient, names: string[]): Promise<{ id: string; name: string }[]> {
  if (!names.length) return [];
  const known = await labels(z);
  return names.map((n) => {
    const hit = known.find((l) => str(l.labelId) === n || str(l.displayName).toLowerCase() === n.toLowerCase());
    if (!hit) throw new ToolError(`Unknown label: ${n}. Use create_label first.`);
    return { id: str(hit.labelId), name: str(hit.displayName) };
  });
}

export async function search(ctx: ToolCtx, a: { query: string; max_results: number; include_spam_trash: boolean; detail?: "full" | "compact" }) {
  const z = zoho(ctx);
  const f = z.folders;
  const p = parseQuery(a.query, ctx.email);
  const terms = zohoTerms(p.terms);
  const folder = p.folder ? IN_FOLDER[p.folder] : undefined;
  const folderId = folder ? f[folder.key] : undefined;
  if (folder && !folderId) throw new ToolError(`This Zoho mailbox has no ${folder.name} folder.`);
  // Fetch extra when results are filtered here, or grouped into threads, so the page is likely to hold enough threads.
  // The days at the edges of a date range can fill a page on their own, so a range asks for the most Zoho gives.
  const limit = p.after !== undefined || p.before !== undefined ? 200 : p.unread !== undefined || p.starred || p.labels ? 50 : Math.min(50, a.max_results * 2);
  const everywhere = a.include_spam_trash || !!p.anywhere;
  // Zoho's search leaves Spam and Trash out unless the search key says otherwise.
  const searchFor = async (keys: string[]) => {
    const searchKey = [...keys, ...(everywhere || folderId === f.spam || folderId === f.trash ? ["inclspamtrash:true"] : [])].join("::");
    return arr<ZMsg>(await z.request("mail", "GET", "messages/search", { query: { searchKey, limit } }));
  };
  if (p.labels && p.labels.length > 1) throw new ToolError("Zoho accounts can be searched for one label at a time. Search for each on its own.");
  let list: ZMsg[];
  let full = false;
  let note: string | undefined;
  if (terms.length || p.after !== undefined || p.before !== undefined) {
    if (p.labels) throw new ToolError("label: cannot be combined with other search words for Zoho accounts. Search for the label on its own.");
    // Zoho takes whole days in the mailbox's own time zone, both included, so these are the first and last day it can be anywhere. The exact times are applied below.
    const dates = [...(p.after !== undefined ? [`fromDate:${dmy(p.after - 12 * HOUR)}`] : []), ...(p.before !== undefined ? [`toDate:${dmy(p.before + 14 * HOUR)}`] : [])];
    list = await searchFor([...(folder ? [`in:${folder.name}`] : []), ...terms, ...dates]);
    full = list.length >= limit;
  } else {
    // Without words to search for, the folder (the Inbox by default) or the label is listed directly, newest first.
    let label: string | undefined;
    if (p.labels) {
      const [name] = p.labels;
      const known = await labels(z);
      const hit = known.find((l) => str(l.labelId) === name || str(l.displayName) === name) ?? known.find((l) => labelKey(str(l.displayName)) === labelKey(name));
      if (!hit) throw noLabel(name);
      label = str(hit.labelId);
    }
    const query = {
      folderId: folderId ?? (label ? undefined : f.inbox),
      labelid: label,
      status: p.unread === undefined ? undefined : p.unread ? "unread" : "read",
      flaggedMails: p.starred ? true : undefined,
      // A listing leaves out archived and sent mail unless asked. With a folder given, only that folder is meant.
      includearchive: label && !folder ? true : undefined,
      includesent: label && !folder ? true : undefined,
      includeto: true,
      limit,
    };
    list = arr<ZMsg>(await z.request("mail", "GET", "messages/view", { query }));
    full = list.length >= limit;
    // That listing reads one folder. A search reaches the others; the listing stays for new mail the search may not show yet.
    if (!folder && !p.labels) {
      const key = p.starred ? "has:flags" : p.unread ? "newMails" : everywhere ? "fromDate:01-Jan-1970" : undefined;
      if (key) {
        // What the Inbox gave is still worth having.
        const found = await searchFor([key]).catch((e) => {
          if (!(e instanceof ZohoError)) throw e;
          return undefined;
        });
        if (!found) note = "Only the Inbox was searched, because Zoho refused the wider search. Add in: to search another folder.";
        else {
          full ||= found.length >= limit;
          const seen = new Set(list.map((m) => str(m.messageId)));
          list = [...list, ...found.filter((m) => !seen.has(str(m.messageId)))].sort((x, y) => when(y) - when(x));
          if (key === "newMails") note = "Outside the Inbox, unread mail comes from Zoho's new mail search, which may not list all of it.";
        }
      } else note = `Only the Inbox was searched${p.unread === false ? " for read mail" : ""}. Add in: to search another folder.`;
    }
  }
  // Spam and Trash are left out unless asked for, as Gmail leaves them out.
  const hidden = a.include_spam_trash || p.anywhere || folder ? new Set<string>() : new Set([f.spam, f.trash]);
  const hits = list.filter((m) => {
    if (!DIGITS.test(str(m.folderId)) || !DIGITS.test(str(m.messageId))) return false;
    if (hidden.has(str(m.folderId))) return false;
    if (folderId && str(m.folderId) !== folderId) return false;
    if (p.unread !== undefined && isUnread(m) !== p.unread) return false;
    if (p.starred && !isFlagged(m)) return false;
    const t = when(m);
    if (p.after !== undefined && !(t >= p.after)) return false;
    if (p.before !== undefined && !(t < p.before)) return false;
    return true;
  });
  const byThread = new Map<string, ZMsg[]>();
  for (const m of hits) byThread.set(threadOf(m), [...(byThread.get(threadOf(m)) ?? []), m]);
  const threads = [...byThread].slice(0, a.max_results).map(([id, msgs]) => {
    // An unsent draft is not the latest message, unless the thread holds nothing else.
    const real = msgs.filter((m) => str(m.folderId) !== f.drafts);
    const newest = (real.length ? real : msgs).reduce((x, y) => (when(y) > when(x) ? y : x));
    return {
      thread_id: id,
      subject: str(newest.subject),
      from: fromOf(newest),
      date: isoOf(when(newest)),
      messages: Math.max(msgs.length, Number(str(newest.threadCount)) || 0),
      ...(real.length < msgs.length ? { has_draft: true } : {}),
      ...(a.detail === "compact" ? {} : { labels: labelsOf(newest, f) }),
      snippet: a.detail === "compact" ? str(newest.summary).slice(0, 100) : str(newest.summary),
    };
  });
  const more = byThread.size > a.max_results || full;
  if (full && threads.length < a.max_results && hits.length < list.length) note = [note, `Older messages were not checked for this.${p.labels ? "" : " Use an earlier before: date to reach them."}`].filter(Boolean).join(" ");
  return { account: ctx.alias, threads, ...(more ? { more: true } : {}), ...(note ? { note } : {}) };
}

// ---- labels

// Zoho labels stand in for Gmail labels; INBOX, UNREAD and STARRED map to the folder, read state and flag.
const SYSTEM = ["INBOX", "UNREAD", "STARRED"];

export async function listLabels(ctx: ToolCtx) {
  const list = await labels(zoho(ctx));
  return {
    account: ctx.alias,
    labels: [...SYSTEM.map((n) => ({ id: n, name: n, type: "system" })), ...list.map((l) => ({ id: str(l.labelId), name: str(l.displayName), type: "user" }))],
  };
}

export async function createLabel(ctx: ToolCtx, a: { name: string }) {
  // Zoho gives a new label its default colour.
  const l = await zoho(ctx).request<Label>("mail", "POST", "labels", { body: { displayName: plain("name", a.name) } });
  return { account: ctx.alias, id: str(l.labelId), name: str(l.displayName) || a.name };
}

// ---- organising: every message in the thread is changed, as Gmail does for a thread.

/** One updatemessage call for the given messages; nothing is sent when there are none. */
async function update(z: ZohoClient, mode: string, msgs: ZMsg[], extra: Record<string, unknown> = {}) {
  const ids = [...new Set(msgs.map((m) => str(m.messageId)))];
  if (ids.length) await z.request("mail", "PUT", "updatemessage", { body: { mode, messageId: ids, ...extra } });
}

const done = (ctx: ToolCtx, id: string, added: string[], removed: string[]) => ({ account: ctx.alias, thread_id: id, added, removed });
// Zoho's archive keeps mail in its folder or moves it to Archive; mail in either place counts as the Inbox's.
const inInbox = (z: ZohoClient) => (m: ZMsg) => str(m.folderId) === z.folders.inbox || (!!z.folders.archive && str(m.folderId) === z.folders.archive);

export async function archive(ctx: ToolCtx, a: { thread_id: string }) {
  const z = zoho(ctx);
  const { id, msgs } = await threadMessages(z, a.thread_id);
  await update(z, "archiveMails", msgs.filter((m) => str(m.folderId) === z.folders.inbox));
  return done(ctx, id, [], ["INBOX"]);
}

export async function markRead(ctx: ToolCtx, a: { thread_id: string; read: boolean }) {
  const z = zoho(ctx);
  const { id, msgs } = await threadMessages(z, a.thread_id);
  await update(z, a.read ? "markAsRead" : "markAsUnread", msgs.filter((m) => isUnread(m) === a.read));
  return a.read ? done(ctx, id, [], ["UNREAD"]) : done(ctx, id, ["UNREAD"], []);
}

export async function star(ctx: ToolCtx, a: { thread_id: string; starred: boolean }) {
  const z = zoho(ctx);
  const { id, msgs } = await threadMessages(z, a.thread_id);
  if (a.starred) await update(z, "setFlag", msgs.filter((m) => !isFlagged(m)), { flagid: "important", isArchive: true });
  else await update(z, "setFlag", msgs.filter(isFlagged), { flagid: "flag_not_set", isArchive: true });
  return a.starred ? done(ctx, id, ["STARRED"], []) : done(ctx, id, [], ["STARRED"]);
}

export async function modifyLabels(ctx: ToolCtx, a: { thread_id: string; add: string[]; remove: string[] }) {
  const z = zoho(ctx);
  const has = (list: string[], n: string) => list.some((x) => x.toUpperCase() === n);
  // These are folders or states in Zoho, not labels, so they cannot be set here.
  for (const n of [...a.add, ...a.remove]) refuseState(n, n, "Zoho", "Zoho Mail");
  const custom = (list: string[]) => list.filter((n) => !SYSTEM.includes(n.toUpperCase()));
  const add = await labelIds(z, custom(a.add));
  const remove = await labelIds(z, custom(a.remove));
  const { id, msgs } = await threadMessages(z, a.thread_id);
  // Trash and Spam are not moved to the Inbox here. Checked first, so a refusal leaves nothing half done.
  const stuck = has(a.add, "INBOX") ? msgs.filter((m) => [z.folders.trash, z.folders.spam].includes(str(m.folderId))) : [];
  const where = "in Trash or Spam";
  const how = "Use untrash for Trash; move Spam in Zoho Mail.";
  if (stuck.length && !msgs.some(inInbox(z))) throw new ToolError(`This thread is ${where}, so modify_labels cannot move it to the Inbox. ${how}`);
  if (add.length) await update(z, "applyLabel", msgs, { labelId: add.map((l) => l.id), isArchive: true });
  if (remove.length) await update(z, "removeLabel", msgs, { labelId: remove.map((l) => l.id), isArchive: true });
  if (has(a.add, "UNREAD")) await update(z, "markAsUnread", msgs.filter((m) => !isUnread(m)));
  if (has(a.remove, "UNREAD")) await update(z, "markAsRead", msgs.filter(isUnread));
  if (has(a.add, "STARRED")) await update(z, "setFlag", msgs.filter((m) => !isFlagged(m)), { flagid: "important", isArchive: true });
  if (has(a.remove, "STARRED")) await update(z, "setFlag", msgs.filter(isFlagged), { flagid: "flag_not_set", isArchive: true });
  // INBOX is the Inbox folder here. Removing it archives the inbox messages; adding it unarchives them.
  if (has(a.remove, "INBOX")) await update(z, "archiveMails", msgs.filter((m) => str(m.folderId) === z.folders.inbox));
  if (has(a.add, "INBOX")) await update(z, "unArchiveMails", msgs.filter(inInbox(z)));
  const sys = (list: string[]) => list.filter((n) => SYSTEM.includes(n.toUpperCase())).map((n) => n.toUpperCase());
  const result = done(ctx, id, [...sys(a.add), ...add.map((l) => l.name)], [...sys(a.remove), ...remove.map((l) => l.name)]);
  return stuck.length ? { ...result, note: `Messages ${where} were not moved. ${how}` } : result;
}

/** Moves the thread to Trash, skipping messages already there. A single message's thread id then names Trash. */
export async function trash(ctx: ToolCtx, a: { thread_id: string }) {
  const z = zoho(ctx);
  const { id, msgs } = await threadMessages(z, a.thread_id);
  const moving = msgs.filter((m) => str(m.folderId) !== z.folders.trash);
  await update(z, "moveMessage", moving, { destfolderId: z.folders.trash, isArchive: true });
  const single = "ref" in parseThread(id) && msgs[0] ? threadOf({ ...msgs[0], folderId: z.folders.trash }) : id;
  return { account: ctx.alias, thread_id: single, trashed: true };
}

/** Moves the thread's messages in Trash back to the Inbox. The original folder is not remembered. */
export async function untrash(ctx: ToolCtx, a: { thread_id: string }) {
  const z = zoho(ctx);
  const { id, msgs } = await threadMessages(z, a.thread_id, z.folders.trash);
  await update(z, "moveMessage", msgs, { destfolderId: z.folders.inbox, isArchive: true });
  const single = "ref" in parseThread(id) && msgs[0] ? threadOf({ ...msgs[0], folderId: z.folders.inbox }) : id;
  return { account: ctx.alias, thread_id: single, trashed: false };
}

// ---- drafts

const fwdSubject = (s: string) => (/^fwd?:/i.test(s) ? s : `Fwd: ${s}`);

/** The draft's details. Refuses anything outside Drafts, so the draft tools cannot touch received mail. Not found and not a draft give the same error. */
async function draftOnly(z: ZohoClient, draftId: string): Promise<{ ref: Ref; m: ZMsg }> {
  const ref = parseRef(draftId, "draft id");
  if (ref.folderId !== z.folders.drafts) throw new ToolError("Draft not found.");
  try {
    const m = await z.request<ZMsg>("mail", "GET", path(ref, "details"));
    return { ref, m: { ...m, folderId: ref.folderId, messageId: ref.messageId } };
  } catch (e) {
    if (is404(e)) throw new ToolError("Draft not found.");
    throw e;
  }
}

const newDraftId = (z: ZohoClient, created: { messageId?: string | number }) => {
  const id = str(created.messageId);
  if (!DIGITS.test(id)) throw new ToolError("Zoho did not return an id for the new draft.");
  return idOf({ folderId: z.folders.drafts, messageId: id });
};

/** Header values from Zoho's header call, which answers `{ headerContent: { Name: [values] } }`. */
async function headersOf(z: ZohoClient, r: Ref): Promise<(name: string) => string> {
  const res = await z.request<{ headerContent?: Record<string, string[] | string> }>("mail", "GET", path(r, "header"), { query: { raw: false } });
  const all = res.headerContent ?? {};
  return (name: string) => {
    const key = Object.keys(all).find((k) => k.toLowerCase() === name.toLowerCase());
    const v = key ? all[key] : undefined;
    return (Array.isArray(v) ? v.join(", ") : str(v)).trim();
  };
}

/**
 * Copies a message's attachments for a new message: each is downloaded and uploaded again. Attachments over the size limit
 * are listed in `skipped` and not copied.
 */
async function carryAttachments(z: ZohoClient, r: Ref, list: AttInfo[]): Promise<{ attachments: Upload[]; skipped: string[] }> {
  const attachments: Upload[] = [];
  const skipped: string[] = [];
  for (const att of list) {
    const name = str(att.attachmentName).replace(/[\x00-\x1f\x7f/\\]/g, "").trim() || "attachment";
    const size = Number(att.attachmentSize);
    if (!Number.isFinite(size) || size > MAX_ATTACHMENT_BYTES) {
      skipped.push(name);
      continue;
    }
    const got = await z.request<ZohoBinary>("mail", "GET", path(r, `attachments/${enc(str(att.attachmentId))}`), { binary: true });
    if (got.bytes.byteLength > MAX_ATTACHMENT_BYTES) {
      skipped.push(name);
      continue;
    }
    const up = await z.request<unknown>("mail", "POST", "messages/attachments", { query: { fileName: name }, raw: new Uint8Array(got.bytes) });
    const u = (Array.isArray(up) ? up[0] : up) as Partial<Upload> | undefined;
    if (!u?.storeName || !u.attachmentPath) throw new ToolError("Zoho did not accept an attachment upload.");
    attachments.push({ storeName: u.storeName, attachmentPath: u.attachmentPath, attachmentName: u.attachmentName || name });
  }
  return { attachments, skipped };
}

type DraftIn = { to?: string[]; cc?: string[]; bcc?: string[]; subject?: string; body?: string; html_body?: string; from?: string };

/** The fields of a new Zoho message. Empty recipient lists are left out. */
function messageFields(ctx: ToolCtx, a: DraftIn & { to: string[]; subject: string; body: string }) {
  return {
    fromAddress: a.from ? zAddrs([a.from]) : ctx.email,
    toAddress: zAddrs(a.to),
    ...(a.cc?.length ? { ccAddress: zAddrs(a.cc) } : {}),
    ...(a.bcc?.length ? { bccAddress: zAddrs(a.bcc) } : {}),
    subject: plain("Subject", a.subject),
    // Zoho keeps one body per message, so an HTML draft carries the HTML only.
    content: a.html_body ?? a.body,
    mailFormat: a.html_body !== undefined ? "html" : "plaintext",
  };
}

/** POST /messages with mode "draft" saves a draft in Drafts. Nothing is sent. */
export async function createDraft(ctx: ToolCtx, a: DraftIn & { to: string[]; subject: string; body: string }) {
  const z = zoho(ctx);
  const d = await z.request<{ messageId?: string | number }>("mail", "POST", "messages", { body: { ...messageFields(ctx, a), mode: "draft" } });
  const draftId = newDraftId(z, d);
  return { account: ctx.alias, draft_id: draftId, thread_id: `m${draftId}` };
}

export async function replyDraft(ctx: ToolCtx, a: { thread_id: string; body: string; html_body?: string; reply_all: boolean }) {
  const z = zoho(ctx);
  const { id, msgs } = await threadMessages(z, a.thread_id);
  const sent = msgs.filter((m) => str(m.folderId) !== z.folders.drafts);
  const kept = sent.filter((m) => ![z.folders.spam, z.folders.trash].includes(str(m.folderId)));
  let unchecked: string | undefined;
  const target = await replyTarget(kept.length ? kept : sent, ownerEntry(ctx.email), a.reply_all, {
    ...headerEntries,
    parties: (m) => ({ from: addrList(m.fromAddress), to: addrList(m.toAddress), cc: addrList(m.ccAddress), sent: str(m.folderId) === z.folders.sent }),
    // A listing leaves the reply address out, so the headers are read, for this one message.
    replyTo: async (m) => {
      const header = await headersOf(z, refOf(m)).catch(() => undefined);
      const value = header?.("Reply-To") ?? "";
      // Every message has a From header, so an answer without one shows nothing.
      if (!value && !header?.("From")) unchecked = "The reply address (Reply-To) of this message could not be checked, so it is not used. Check the address before sending.";
      // Zoho escapes the brackets in a listing. Should it do so here too, "x@y.test&gt" must not pass for an address.
      return mailboxes(value.includes("<") ? value : value.replace(/&lt;/g, "<").replace(/&gt;/g, ">"));
    },
  });
  const last = target.message;
  const to = target.to.map((x) => x.address);
  const cc = target.cc.map((x) => x.address);
  const skipped = kept.length === sent.length ? undefined
    : kept.length ? "Messages in Spam or Trash were skipped when choosing who to reply to."
    : "The whole thread is in Spam or Trash. Check the address before sending.";
  const note = [unchecked, skipped, target.note].filter(Boolean).join(" ");
  // Zoho's reply action sets the subject and the reply headers itself.
  const d = await z.request<{ messageId?: string | number }>("mail", "POST", `messages/${enc(str(last.messageId))}`, {
    body: {
      action: a.reply_all ? "replyall" : "reply",
      mode: "draft",
      fromAddress: ctx.email,
      toAddress: zAddrs(to),
      ...(cc.length ? { ccAddress: zAddrs(cc) } : {}),
      content: a.html_body ?? a.body,
      mailFormat: a.html_body !== undefined ? "html" : "plaintext",
    },
  });
  return { account: ctx.alias, draft_id: newDraftId(z, d), thread_id: id, to, cc, ...(target.warning ? { recipient_warning: target.warning } : {}), ...(note ? { note } : {}) };
}

/** Zoho cannot forward as a draft, so the draft is a new message that quotes the original and carries its attachments. */
export async function forwardDraft(ctx: ToolCtx, a: { message_id: string; to: string[]; body: string }) {
  const z = zoho(ctx);
  const { ref, data: m } = await locate<ZMsg>(z, parseRef(a.message_id, "message id"), "details");
  const content = await contentOf(z, ref);
  const quoted = [
    "---------- Forwarded message ---------",
    `From: ${fromOf(m)}`,
    `Date: ${isoOf(when(m))}`,
    `Subject: ${str(m.subject)}`,
    `To: ${fmtList(m.toAddress)}`,
    "",
    asText(content),
  ].join("\n");
  const carried = hasAttachment(m) ? await carryAttachments(z, ref, await attachmentList(z, ref)) : { attachments: [], skipped: [] };
  const d = await z.request<{ messageId?: string | number }>("mail", "POST", "messages", {
    body: {
      ...messageFields(ctx, { to: a.to, subject: fwdSubject(str(m.subject)), body: a.body ? `${a.body}\n\n${quoted}` : quoted }),
      mode: "draft",
      ...(carried.attachments.length ? { attachments: carried.attachments } : {}),
    },
  });
  const draftId = newDraftId(z, d);
  const skipped = carried.skipped.length ? { skipped_attachments: carried.skipped, note: `Attachments over the ${MAX_ATTACHMENT_BYTES} byte limit were not carried over.` } : {};
  const names = carried.attachments.map((x) => x.attachmentName);
  return { account: ctx.alias, draft_id: draftId, thread_id: `m${draftId}`, ...(names.length ? { attachments: names } : {}), ...skipped };
}

/** A draft as Zoho holds it, with what is needed to write it again: recipients, reply headers and attachments. A list in `given` replaces the draft's. */
async function readDraft(z: ZohoClient, draftId: string, withContent: boolean, given: { to?: string[]; cc?: string[]; bcc?: string[] } = {}) {
  const { ref, m } = await draftOnly(z, draftId);
  const header = await headersOf(z, ref);
  const content = withContent ? await contentOf(z, ref) : "";
  // Zoho lists inline images only when asked, and hasAttachment may not count them. A body without <img> shows none.
  const info = !withContent || hasAttachment(m) || /<img\b/i.test(content)
    ? await z.request<{ attachments?: AttInfo[]; inline?: AttInfo[] }>("mail", "GET", path(ref, "attachmentinfo"), { query: { includeInline: true } })
    : {};
  if (arr(info.inline).length) throw new ToolError("This draft has an image inside the text, which these tools cannot carry over. Finish it in Zoho Mail.");
  const carried = hasAttachment(m) ? await carryAttachments(z, ref, arr<AttInfo>(info.attachments)) : { attachments: [], skipped: [] };
  // Dropping an attachment would change what the owner wrote, so a draft whose attachment cannot be carried is refused.
  if (carried.skipped.length) throw new ToolError(`This draft has an attachment over the ${MAX_ATTACHMENT_BYTES} byte limit, which these tools cannot carry over. Finish it in Zoho Mail.`);
  const people = (raw: unknown) => allRead(addrList(raw), (address) => /^[^\s@]+@[^\s@]+$/.test(address), "Zoho Mail").map((x) => x.address);
  const reply = {
    ...(header("In-Reply-To") ? { inReplyTo: plain("In-Reply-To", header("In-Reply-To")) } : {}),
    ...(header("References") ? { refHeader: plain("References", header("References")) } : {}),
  };
  return {
    ref,
    m,
    content,
    to: given.to ?? people(m.toAddress),
    cc: given.cc ?? people(m.ccAddress),
    bcc: given.bcc ?? people(header("Bcc")),
    reply,
    attachments: carried.attachments,
  };
}

/** Deletes a draft from Drafts. Resolves false instead of throwing when Zoho refuses. */
async function removeDraft(z: ZohoClient, r: Ref): Promise<boolean> {
  try {
    await z.request("mail", "DELETE", path(r));
    return true;
  } catch {
    return false;
  }
}

/** Zoho cannot change a draft, so a new one is written with the changes and the old one deleted. The draft id changes. */
export async function updateDraft(ctx: ToolCtx, a: DraftIn & { draft_id: string; body: string }) {
  const z = zoho(ctx);
  const old = await readDraft(z, a.draft_id, false, a);
  const fields = messageFields(ctx, { to: old.to, cc: old.cc, bcc: old.bcc, subject: a.subject ?? str(old.m.subject), body: a.body, html_body: a.html_body });
  // The sender of an existing draft is not changed on update.
  const fromAddress = str(old.m.fromAddress) || ctx.email;
  const d = await z.request<{ messageId?: string | number }>("mail", "POST", "messages", {
    body: { ...fields, fromAddress, mode: "draft", ...old.reply, ...(old.attachments.length ? { attachments: old.attachments } : {}) },
  });
  const draftId = newDraftId(z, d);
  const removed = await removeDraft(z, old.ref);
  return {
    account: ctx.alias,
    draft_id: draftId,
    thread_id: hasThread(old.m) ? str(old.m.threadId) : `m${draftId}`,
    note: removed ? "Zoho cannot change a draft in place, so it was replaced: use the new draft_id." : "Zoho cannot change a draft in place, so a new draft was written, but the old one could not be deleted and is still in Drafts.",
  };
}

export async function deleteDraft(ctx: ToolCtx, a: { draft_id: string }) {
  const z = zoho(ctx);
  const { ref } = await draftOnly(z, a.draft_id);
  await z.request("mail", "DELETE", path(ref));
  return { account: ctx.alias, draft_id: a.draft_id, deleted: true };
}

/**
 * Zoho cannot send a saved draft, so its fields are sent as a new message and the draft is then deleted.
 * If the send fails, the draft stays and the error is returned. The send is never repeated.
 */
export async function sendDraft(ctx: ToolCtx, a: { draft_id: string }) {
  const z = zoho(ctx);
  const d = await readDraft(z, a.draft_id, true);
  if (!d.to.length && !d.cc.length && !d.bcc.length) throw new ToolError("The draft has no recipients.");
  const body = {
    fromAddress: str(d.m.fromAddress) || ctx.email,
    toAddress: d.to.join(","),
    ...(d.cc.length ? { ccAddress: d.cc.join(",") } : {}),
    ...(d.bcc.length ? { bccAddress: d.bcc.join(",") } : {}),
    subject: plain("Subject", str(d.m.subject)),
    content: d.content,
    mailFormat: looksHtml(d.content) ? "html" : "plaintext",
    ...d.reply,
    ...(d.attachments.length ? { attachments: d.attachments } : {}),
  };
  const sent = await z.request<{ messageId?: string | number }>("mail", "POST", "messages", { body, once: true });
  const raw = sent.messageId;
  const sentId = typeof raw === "string" ? raw : typeof raw === "number" && Number.isSafeInteger(raw) ? String(raw) : "";
  if (!DIGITS.test(sentId) || /^0+$/.test(sentId)) throw new ToolError(SEND_UNCONFIRMED);
  const messageId = idOf({ folderId: z.folders.sent, messageId: sentId });
  const removed = await removeDraft(z, d.ref);
  return {
    account: ctx.alias,
    message_id: messageId,
    thread_id: hasThread(d.m) ? str(d.m.threadId) : `m${messageId}`,
    sent: true,
    ...(removed ? {} : { draft_deleted: false, note: "The mail was sent, but the draft could not be deleted and is still in Drafts." }),
  };
}

export async function checkNewMail(): Promise<never> {
  throw new ToolError("check_new_mail is answered by the hub");
}

// ---- new mail, for the Hub's events and check_new_mail

export interface ZohoNewMail {
  // Zoho's own message id, which stays the same when the message moves folder. Use it for the seen ids.
  id: string;
  // The Postie message and thread ids, for get_thread.
  messageId: string;
  threadId: string;
  t: number;
  from: string;
  to: string;
  subject: string;
}

const PAGE = 100;

/**
 * Mail in the Inbox (received) or Sent (sent) folder with a time at or after `since`, newest first, reading at most `pages`
 * listings of 100. `complete` is false when the last listing read was full and still inside the window, so older mail
 * in the window may be missing. Charge each listing before dispatch so a failed page still counts.
 */
export async function recentMail(z: ZohoClient, kind: "received" | "sent", since: number, pages: number, chargePage: () => void): Promise<{ items: ZohoNewMail[]; complete: boolean }> {
  const folderId = kind === "sent" ? z.folders.sent : z.folders.inbox;
  const items: ZohoNewMail[] = [];
  for (let page = 0; page < pages; page++) {
    chargePage();
    const list = arr<ZMsg>(await z.request("mail", "GET", "messages/view", { query: { folderId, start: page * PAGE + 1, limit: PAGE, sortorder: false, includeto: true } }));
    let past = false;
    for (const m of list) {
      const t = when(m);
      if (!DIGITS.test(str(m.messageId)) || !DIGITS.test(str(m.folderId))) continue;
      if (t < since) {
        past = true;
        continue;
      }
      items.push({ id: str(m.messageId), messageId: idOf(refOf(m)), threadId: threadOf(m), t, from: fromOf(m), to: fmtList(m.toAddress), subject: str(m.subject) });
    }
    if (list.length < PAGE || past) return { items, complete: true };
  }
  return { items, complete: false };
}

export async function listSendAs(ctx: ToolCtx) {
  const account = await zoho(ctx).request<{ sendMailDetails?: unknown }>("mail", "GET", "");
  if (!Array.isArray(account.sendMailDetails)) throw new ToolError("Zoho did not return send-as details.");
  // The rest of the account record can include private outgoing server configuration.
  const sendAs = account.sendMailDetails.map((entry) => {
    if (typeof entry?.fromAddress !== "string" || !entry.fromAddress.trim()) throw new ToolError("Zoho returned invalid send-as details.");
    return {
      sendAsEmail: entry.fromAddress,
      displayName: typeof entry.displayName === "string" ? entry.displayName : "",
      enabled: entry.status === true,
      verificationStatus: entry.validated === true || entry.validationRequired === false ? "accepted" : "pending",
    };
  });
  return { account: ctx.alias, sendAs };
}
