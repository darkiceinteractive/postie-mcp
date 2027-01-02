// Microsoft Graph versions of the mail tools. Each is wired to its row in src/tools.ts as `outlook`.
// Gmail threads map to Outlook conversations: a thread_id here is a conversationId, and a draft_id is the draft's message id.
// How Gmail ideas map here: labels are categories (INBOX, UNREAD and STARRED are the folder, read state and flag),
// archive is the Archive folder, and filters are inbox rules. Whether a tool may run is decided in hub.ts.
// Ids are Graph immutable ids, so they stay valid when a message moves folder (see graph.ts).
import { fromB64, toB64 } from "./crypto";
import { GmailError, ReauthRequired } from "./gmail";
import { GoogleAuthError } from "./google";
import { type Folders, type GraphClient, GraphError } from "./graph";
import { MicrosoftAuthError } from "./microsoft";
import { MAX_ATTACHMENT_BYTES, NAMELESS, ToolError, refuseState, replyTarget, untrusted } from "./tool-common";
import type { ToolCtx } from "./tools";

type Address = { emailAddress?: { name?: string; address?: string } };
// The fields of a Graph message that these tools select. Not every call asks for every field.
type GMsg = {
  id: string;
  conversationId?: string;
  subject?: string;
  from?: Address;
  toRecipients?: Address[];
  ccRecipients?: Address[];
  bccRecipients?: Address[];
  replyTo?: Address[];
  receivedDateTime?: string;
  internetMessageId?: string;
  body?: { contentType?: string; content?: string };
  bodyPreview?: string;
  isRead?: boolean;
  isDraft?: boolean;
  flag?: { flagStatus?: string };
  categories?: string[];
  parentFolderId?: string;
  hasAttachments?: boolean;
};
type List<T> = { value?: T[]; "@odata.nextLink"?: string };

const enc = encodeURIComponent;
// $select lists, to keep Graph replies small.
const LIST_FIELDS = "id,conversationId,subject,from,receivedDateTime,bodyPreview,isRead,isDraft,flag,categories,parentFolderId";
const THREAD_FIELDS = `${LIST_FIELDS},toRecipients,ccRecipients,internetMessageId,body,hasAttachments`;

// The handlers here run only for Microsoft accounts, where hub.ts sets ctx.graph.
const graph = (ctx: ToolCtx): GraphClient => {
  if (!ctx.graph) throw new ToolError("This tool needs a Microsoft account");
  return ctx.graph;
};

/** Formats as `Name <address>`, or just the address when the name is empty or the same as it. */
export const fmtAddress = (a: Address | undefined): string => {
  const name = a?.emailAddress?.name?.trim() ?? "";
  const address = a?.emailAddress?.address?.trim() ?? "";
  return name && name.toLowerCase() !== address.toLowerCase() ? `${name} <${address}>` : address;
};
const fmtList = (list: Address[] | undefined) => (list ?? []).map(fmtAddress).filter(Boolean).join(", ");

// Same rules as src/mime.ts: no control characters, one plain address, optional display name.
export function recipient(raw: string): Address {
  if (/[\x00-\x1f\x7f]/.test(raw)) throw new ToolError("address contains a control character");
  // The pattern below takes time that grows with the square of the length.
  if (raw.length > 998) throw new ToolError("address is too long (limit 998 characters)");
  const value = raw.trim();
  const m = /^(.*?)\s*<([^<>]+)>$/.exec(value);
  const address = (m ? m[2] : value).trim();
  const name = m ? m[1].trim().replace(/^"|"$/g, "") : "";
  if (!/^[^@\s,<>"[\].]+(?:\.[^@\s,<>"[\].]+)*@[^@\s,<>"[\]]+$/.test(address)) throw new ToolError(`invalid address: ${value}`);
  return { emailAddress: name ? { address, name } : { address } };
}
const recipients = (list: string[] | undefined) => (list ?? []).map(recipient);

/** Same control character check as checkValue in mime.ts, for values that Graph turns into headers. */
function plain(name: string, value: string): string {
  if (/[\x00-\x1f\x7f]/.test(value)) throw new ToolError(`${name} contains a control character`);
  return value;
}

/** Gmail style label names for a message: from its folder, draft, read and flag state, then its categories. Archive has no label. */
function labelsOf(m: GMsg, folders: Folders): string[] {
  const out: string[] = [];
  const folder = m.parentFolderId;
  if (folder) {
    if (folder === folders.inbox) out.push("INBOX");
    else if (folder === folders.junkemail) out.push("SPAM");
    else if (folder === folders.deleteditems) out.push("TRASH");
    else if (folder === folders.sentitems) out.push("SENT");
  }
  if (m.isDraft) out.push("DRAFT");
  if (m.isRead === false) out.push("UNREAD");
  if (m.flag?.flagStatus === "flagged") out.push("STARRED");
  return [...out, ...(m.categories ?? [])];
}

// ---- search

/** One condition for the provider's own search. Without a field it is a word or a phrase to find anywhere. */
export interface Term {
  field?: string;
  /** Without quotes. `raw` is as it was written. */
  text: string;
  raw: string;
  quoted: boolean;
  not?: boolean;
}
/** Conditions that must all match, or of which any may. */
export type Terms = Term | { all: Terms[]; not?: boolean } | { any: Terms[]; not?: boolean };

/** A parsed Gmail query. `terms` go to the provider's search, and all of them must match; the other fields are filters that search() applies itself. */
interface Parsed {
  terms: Terms[];
  unread?: boolean;
  starred?: boolean;
  folder?: keyof Folders;
  anywhere?: boolean;
  after?: number;
  before?: number;
  labels?: string[];
}

// Gmail `in:` values and the Graph folder each one means.
const IN_FOLDER: Record<string, keyof Folders> = { inbox: "inbox", spam: "junkemail", trash: "deleteditems", sent: "sentitems", draft: "drafts", drafts: "drafts", archive: "archive" };
// The names labelsOf() gives to folders and states, which are no categories.
const SYSTEM_LABEL: Record<string, [op: string, value: string]> = {
  inbox: ["in", "inbox"], sent: ["in", "sent"], draft: ["in", "drafts"], spam: ["in", "spam"], trash: ["in", "trash"], unread: ["is", "unread"], starred: ["is", "starred"],
};
/** Gmail finds a label whatever its letter case, and takes a space, "-" and "_" for the same. */
export const labelKey = (name: string) => name.toLowerCase().replace(/[\s_]/g, "-");
export const noLabel = (name: string) => new ToolError(`This account has no label "${name}". list_labels shows the names.`);
const DAY = 86_400_000;

/** Gmail's newer_than and older_than values to a time. Months count as 30 days and years as 365. More than 36,500 days is refused. */
function relative(v: string): number | undefined {
  const m = /^(\d{1,4})([dmy])$/i.exec(v);
  if (!m) return undefined;
  const n = Number(m[1]) * { d: 1, m: 30, y: 365 }[m[2].toLowerCase() as "d" | "m" | "y"];
  return n > 36_500 ? undefined : Date.now() - n * DAY;
}

function absolute(v: string): number | undefined {
  const m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(v);
  if (!m) return undefined;
  const t = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const d = new Date(t);
  // Date.UTC rolls 2026-13-45 over into a later date; refuse it instead.
  return d.getUTCFullYear() === Number(m[1]) && d.getUTCMonth() === Number(m[2]) - 1 && d.getUTCDate() === Number(m[3]) ? t : undefined;
}

// These become filters or say where to look, so they cannot be part of an OR or stand in brackets.
const FILTER = /^(is|in|label|category|newer_than|older_than|newer|older|since|after|before)$/;
// The last six are Outlook's own.
const FIELD = /^(from|to|cc|bcc|subject|body|attachment|participants|recipients|importance|kind)$/;
const OPERATOR = /^-?(from|to|cc|bcc|subject|body|attachment|participants|recipients|importance|kind|is|in|has|label|category|filename|larger|smaller|size|list|deliveredto|rfc822msgid|newer_than|older_than|newer|older|since|after|before):/i;
const NO_OR = "OR cannot be used with is:, in:, label: or a date on Microsoft or Zoho accounts, and needs words on both sides. Search for each part on its own.";
// A word of only these, as the "-" in "Review - Q3", is not searched for.
const SIGNS = /^[\p{P}\p{Sm}\p{Sk}\p{Sc}\s]*$/u;

/**
 * Reads a Gmail query. Operators that a provider's search does not know become filters; the rest is left as terms for that search.
 * What cannot be asked the same way is refused: a wider or different search would read as the answer. `me` is the account's address.
 */
export function parseQuery(q: string, me = "me"): Parsed {
  const out: Parsed = { terms: [] };
  let at = 0;
  let skipped = false;
  const only = <K extends "unread" | "folder">(key: K, value: Parsed[K], token: string) => {
    if (out[key] !== undefined && out[key] !== value) throw new ToolError(`${token} does not go with another condition in this search. Search for each on its own.`);
    out[key] = value;
  };
  const unavailable = (token: string) => new ToolError(`${token} is not available for Microsoft or Zoho accounts. Leave it out and search again.`);
  const space = () => {
    while (/\s/.test(q[at] ?? "")) at++;
  };
  // The text up to the next space or bracket. Quotes hold it together, and so does a pair of brackets inside a word, as in "call(back)".
  const word = () => {
    let text = "";
    const open: [at: number, length: number][] = [];
    for (; at < q.length && !/\s/.test(q[at]); at++) {
      const close = q[at] === '"' ? q.indexOf('"', at + 1) : -1;
      if (close > 0) {
        // A quoted phrase is a word of its own, also when it touches the next one, as in "tax bill"-draft.
        if (text && !/:$|^-$|:-$|\{$/.test(text)) break;
        text += q.slice(at, close + 1);
        at = close + 1;
        break;
      }
      if (/^(OR|AND)$/.test(text) && /^-?["(]/.test(q.slice(at, at + 2))) break;
      if (text === "|") break;
      if (q[at] === '"') continue;
      if (q[at] === ")" && !open.pop()) break;
      if (q[at] === "(") open.push([at, text.length]);
      text += q[at];
    }
    if (!open.length) return text;
    at = open[0][0];
    return text.slice(0, open[0][1]);
  };

  /** Applies one filter. False when the operator is none, or does not take this value. */
  const filter = (op: string, val: string, token: string): boolean => {
    const v = val.toLowerCase();
    const time = op.endsWith("_than") ? relative(val) : absolute(val);
    if (op === "label" && Object.hasOwn(SYSTEM_LABEL, v)) return filter(...SYSTEM_LABEL[v], token);
    if (/^-?is$/.test(op) && (v === "unread" || v === "read")) only("unread", (v === "unread") !== op.startsWith("-"), token);
    else if (op === "is" && v === "starred") out.starred = true;
    else if (op === "in" && v === "anywhere") out.anywhere = true;
    else if (op === "in" && Object.hasOwn(IN_FOLDER, v)) only("folder", IN_FOLDER[v], token);
    else if (/^(newer_than|older_than|after|since|before|newer|older)$/.test(op)) {
      if (time === undefined) throw new ToolError(`Not a date this search understands: ${token}. Write dates as 2026/07/01 and ages as 7d, 2m or 1y.`);
      if (/^(newer|after|since)/.test(op)) out.after = Math.max(time, out.after ?? time);
      else out.before = Math.min(time, out.before ?? time);
    } else if (op === "label") (out.labels ??= []).push(val);
    // These Gmail tabs do not exist here, so no mail is in one.
    else return op === "-category" && /^(social|promotions|updates|forums|reservations|purchases)$/.test(v);
    return true;
  };

  // The conditions up to the end, or up to the bracket that closes this group. `field` is the condition in front of the bracket.
  const group = (inside: boolean, field?: string): Terms[] => {
    const all: Terms[] = [];
    let or = false;
    // Whether the thing before is one that OR can join.
    let left = false;
    const add = (term: Terms) => {
      const last = all.at(-1);
      // OR binds more tightly than a space, so it takes only the condition on each side.
      if (!or) all.push(term);
      else if (last && "any" in last && !last.not) last.any.push(term);
      else all[all.length - 1] = { any: [last!, term] };
      or = false;
      left = true;
    };
    for (space(); at < q.length; space()) {
      if (q[at] === ")") {
        at++;
        if (inside) break;
        skipped = true;
        continue;
      }
      const from = at;
      const bracket = /(-?)\(|(-?)([a-z0-9_]+):\s*\(/iy;
      bracket.lastIndex = at;
      const opened = bracket.exec(q);
      const name = opened?.[3]?.toLowerCase();
      if (opened && (!name || OPERATOR.test(`${name}:`))) {
        const not = !!(opened[1] || opened[2]);
        if (name && FILTER.test(name)) throw new ToolError(`${opened[0]} cannot be used with brackets on Microsoft or Zoho accounts. Write it outside them, once for each value.`);
        if (name && !FIELD.test(name)) throw unavailable(opened[0]);
        at = bracket.lastIndex;
        const terms = group(true, name ?? field);
        if (!terms.length && name) throw new ToolError(`${opened[0]} needs a value after the colon.`);
        skipped ||= !terms.length;
        if (terms.length === 1) add({ ...terms[0], not: not !== !!terms[0].not });
        else if (terms.length) add({ all: terms, not });
        continue;
      }
      let token = word();
      if (token === "AROUND") throw new ToolError("AROUND is not available for Microsoft or Zoho accounts. Leave it out and search again.");
      if (/^-?\{|\}$/.test(token.replace(/"[^"]*"/g, ""))) throw new ToolError("Curly brackets are not available for Microsoft or Zoho accounts. Write (a OR b) instead of {a b}.");
      if (token === "OR" || token === "|") {
        if (!left || or) throw new ToolError(NO_OR);
        or = true;
        continue;
      }
      if (token === "AND") {
        if (or) throw new ToolError(NO_OR);
        skipped = true;
        continue;
      }
      // An operator and a value after a space belong together, as in "from: alice".
      if (OPERATOR.test(token) && token.indexOf(":") === token.length - 1) {
        space();
        const next = at;
        const value = word();
        if (OPERATOR.test(value) || /^(OR|AND|\|)$/.test(value)) at = next;
        else token += value;
      }
      const not = /^-./.test(token);
      const m = OPERATOR.test(token) ? /^-?([^:]+):(.*)$/s.exec(token) : null;
      const op = m?.[1].toLowerCase();
      const raw = m ? m[2] : not ? token.slice(1) : token;
      const val = raw.replace(/"/g, "").replace(/^[\s:]+|[\s:]+$/g, "");
      if (op && !val) throw new ToolError(`${token} needs a value after the colon.`);
      const key = `${not ? "-" : ""}${op}`;
      if (op && FILTER.test(op)) {
        if (inside) throw new ToolError(`${token} cannot be used with brackets on Microsoft or Zoho accounts. Write it outside them, once for each value.`);
        if (or) throw new ToolError(NO_OR);
        left = false;
        if (!filter(key, val, token)) throw unavailable(token);
      } else if (op && !FIELD.test(op)) {
        if (key !== "has" || val.toLowerCase() !== "attachment") throw unavailable(token);
        add({ field: "has", text: "attachment", raw, quoted: false });
      } else if (SIGNS.test(val)) {
        if (op) throw new ToolError(`${token} needs a value after the colon.`);
        skipped = true;
      } else {
        const on = op ?? field;
        const own = on && /^(from|to|cc|bcc|participants|recipients)$/.test(on) && val.toLowerCase() === "me";
        add({ field: on, text: own ? me : val, raw, quoted: !own && raw.includes('"'), not });
      }
      // Nothing above may leave the reader where it was.
      if (at === from) at++;
    }
    if (or) throw new ToolError(NO_OR);
    return all;
  };
  out.terms = group(false);
  if (skipped && !out.terms.length && Object.keys(out).length === 1) throw new ToolError(`There is no word to search for in: ${q.trim()}`);
  return out;
}

// Outlook's own conditions, which Gmail does not have. They are passed on as they are.
const OUTLOOK_FIELD = /^(hasattachments|received|sent)[:<>=]+[^:<>=]/i;

/** Writes the terms in Outlook's search language. Each AND is written out, because Outlook reads two conditions on one field with only a space between them as OR. */
function kql(term: Terms, nested = false): string {
  // Outlook finds nothing for a "-" before brackets, so it goes on each word inside instead.
  if (term.not && !("text" in term)) {
    const turned = ("any" in term ? term.any : term.all).map((t) => ({ ...t, not: !t.not }));
    return kql("any" in term ? { all: turned } : { any: turned }, nested);
  }
  const not = term.not ? "-" : "";
  if ("text" in term) {
    if (term.field === "has") return `${not}hasAttachments:true`;
    if (!term.field && OUTLOOK_FIELD.test(term.raw)) return not + term.raw;
    // These signs and words mean something to Outlook, and quotes make them text.
    const quote = term.quoted || /[:()<>=]|^[-+]|^(NOT|NEAR|ONEAR)$/.test(term.text);
    return `${not}${term.field ? `${term.field}:` : ""}${quote ? `"${term.text}"` : term.text}`;
  }
  const text = "any" in term ? term.any.map((t) => kql(t, true)).join(" OR ") : term.all.map((t) => kql(t, true)).join(" AND ");
  return nested ? `(${text})` : text;
}

// Formats a time as UTC without milliseconds, for a Graph filter.
const iso = (t: number) => new Date(t).toISOString().replace(/\.\d{3}Z$/, "Z");
// A message without a received time (some drafts) counts as oldest, so "newest" is never one of them by accident.
const when = (m: GMsg) => {
  const t = Date.parse(m.receivedDateTime ?? "");
  return Number.isFinite(t) ? t : 0;
};

// Filters are checked here, so older matches sit on later pages. This many are followed at most.
const FILTER_PAGES = 10;

export function extraSearchFolders(query: string, includeSpamTrash: boolean) {
  const parsed = parseQuery(query);
  return parsed.terms.length > 0 && !parsed.folder && (includeSpamTrash || !!parsed.anywhere);
}

export async function search(ctx: ToolCtx, a: { query: string; max_results: number; include_spam_trash: boolean; detail?: "full" | "compact" }) {
  const g = graph(ctx);
  const p = parseQuery(a.query, ctx.email);
  const path = p.folder ? `mailFolders/${p.folder}/messages` : "messages";
  const extraFolders = extraSearchFolders(a.query, a.include_spam_trash);
  const retryOnThrottle = (ctx.callBudget ?? Infinity) >= (extraFolders ? 8 : 4);
  if ((ctx.callBudget ?? Infinity) < (extraFolders ? 4 : 2)) throw new ToolError("This Outlook search exceeds its request budget. Search a single account or a specific folder.");
  // Outlook search cannot be combined with a filter, so with search words these are checked here, on the pages that were fetched.
  const filtered = !!(p.starred || p.labels || (p.terms.length && (p.unread !== undefined || p.after !== undefined || p.before !== undefined)));
  // Fetch extra when the results are filtered here, or grouped into conversations, so the page is likely to hold enough threads.
  const top = filtered ? 50 : Math.min(50, a.max_results * 2);
  let res: List<GMsg>;
  // Next page links still to follow.
  const queue: string[] = [];
  // Requests left for more pages. One is kept back to check a label that nothing was found for.
  let spare = (ctx.callBudget ?? Infinity) - (extraFolders ? 4 : 2) - (p.labels ? 1 : 0);
  if (p.terms.length) {
    // Outlook counts days in the mailbox's own time zone, so the range is a day wider on each side. The exact times are checked below.
    const day = (sign: string, t: number) => {
      // Outside these years there is no mail to leave out, and the date would not have four digits.
      if (!(t > 0 && t < Date.UTC(9999, 0))) return [];
      const text = `received${sign}${iso(t).slice(0, 10)}`;
      return [{ text, raw: text, quoted: false }];
    };
    const all = [...p.terms, ...day(">=", (p.after ?? 0) - DAY), ...day("<", (p.before ?? Infinity) + 2 * DAY - 1)];
    // The text is sent as one quoted $search string, so backslash and quote are escaped.
    const text = kql(all.length > 1 ? { all } : all[0]).replace(/\\/g, "\\\\").replace(/"/g, '\\"');
    const query = { $search: `"${text}"`, $top: top, $select: LIST_FIELDS };
    res = await g.request<List<GMsg>>("GET", path, { query, retryOnThrottle });
    // A mailbox-wide search skips Deleted Items, so those folders are searched on their own when asked for.
    if (extraFolders) {
      const extra = await Promise.all(["junkemail", "deleteditems"].map((f) => g.request<List<GMsg>>("GET", `mailFolders/${f}/messages`, { query, retryOnThrottle })));
      const seen = new Set((res.value ?? []).map((m) => m.id));
      const more = extra.flatMap((r) => r.value ?? []).filter((m) => !seen.has(m.id) && seen.add(m.id));
      queue.push(...extra.flatMap((page) => page["@odata.nextLink"] ?? []));
      res = { value: [...(res.value ?? []), ...more], ...(res["@odata.nextLink"] ? { "@odata.nextLink": res["@odata.nextLink"] } : {}) };
    }
  } else {
    // Outlook requires a property used in $orderby to come first in $filter.
    const filter = [`receivedDateTime ge ${iso(p.after ?? Date.UTC(1900, 0, 1))}`];
    if (p.before !== undefined) filter.push(`receivedDateTime lt ${iso(p.before)}`);
    if (p.unread !== undefined) filter.push(`isRead eq ${!p.unread}`);
    res = await g.request<List<GMsg>>("GET", path, { query: { $filter: filter.join(" and "), $orderby: "receivedDateTime desc", $top: top, $select: LIST_FIELDS }, retryOnThrottle });
  }
  const folders = await g.folders({ retryOnThrottle });
  // Junk and Deleted Items are left out unless asked for, as Gmail leaves out Spam and Trash.
  const hidden = a.include_spam_trash || p.anywhere || p.folder ? new Set<string>() : new Set([folders.junkemail, folders.deleteditems].filter(Boolean));
  const keep = (m: GMsg) => {
    if (m.parentFolderId && hidden.has(m.parentFolderId)) return false;
    if (p.unread !== undefined && m.isRead === p.unread) return false;
    if (p.starred && m.flag?.flagStatus !== "flagged") return false;
    const at = m.receivedDateTime ? Date.parse(m.receivedDateTime) : NaN;
    if (p.after !== undefined && !(at >= p.after)) return false;
    if (p.before !== undefined && !(at < p.before)) return false;
    if (p.labels && !p.labels.every((l) => (m.categories ?? []).some((c) => labelKey(c) === labelKey(l)))) return false;
    return true;
  };
  const hits = (res.value ?? []).filter(keep);
  if (res["@odata.nextLink"]) queue.unshift(res["@odata.nextLink"]);
  if (filtered) {
    const found = () => new Set(hits.map((m) => m.conversationId || m.id)).size;
    for (let pages = 0; pages < FILTER_PAGES && spare > 0 && queue.length && found() < a.max_results; pages++, spare--) {
      // Only the path and query of the link are used, never its host, so a link cannot send the token elsewhere.
      const next = new URL(queue.shift()!);
      if (!next.pathname.startsWith("/v1.0/")) throw new ToolError("Microsoft Graph sent an unexpected next page link");
      const page = await g.request<List<GMsg>>("GET", next.pathname.slice("/v1.0".length), { query: Object.fromEntries(next.searchParams), retryOnThrottle });
      const seen = new Set(hits.map((m) => m.id));
      hits.push(...(page.value ?? []).filter((m) => keep(m) && !seen.has(m.id)));
      if (page["@odata.nextLink"]) queue.push(page["@odata.nextLink"]);
    }
  }
  let unchecked: string | undefined;
  if (p.labels && !hits.length) {
    const known = spare < 0 ? undefined : await categories(g, { retryOnThrottle }).catch((e) => {
      if (!(e instanceof GraphError)) throw e;
      return undefined;
    });
    const missing = known && p.labels.find((l) => !known.some((c) => labelKey(c) === labelKey(l)));
    if (missing !== undefined) throw noLabel(missing);
    if (!known) unchecked = "The list of labels could not be read, so check that the label exists.";
  }
  // Graph refuses $orderby with $search, and the folder searches are appended one after another.
  hits.sort((x, y) => when(y) - when(x));
  // Messages become Gmail style threads by grouping on conversation id, newest first.
  const byConversation = new Map<string, GMsg[]>();
  for (const m of hits) {
    const key = m.conversationId || m.id;
    byConversation.set(key, [...(byConversation.get(key) ?? []), m]);
  }
  const threads = [...byConversation].slice(0, a.max_results).map(([id, msgs]) => {
    // An unsent draft is not the latest message, unless the thread holds nothing else.
    const newest = msgs.find((m) => !m.isDraft) ?? msgs[0];
    return {
      thread_id: id,
      subject: newest.subject ?? "",
      from: fmtAddress(newest.from),
      date: newest.receivedDateTime ?? "",
      messages: msgs.length,
      ...(msgs.some((m) => m.isDraft) ? { has_draft: true } : {}),
      ...(a.detail === "compact" ? {} : { labels: labelsOf(newest, folders) }),
      snippet: a.detail === "compact" ? (newest.bodyPreview ?? "").slice(0, 100) : (newest.bodyPreview ?? ""),
    };
  });
  const more = byConversation.size > a.max_results || queue.length > 0;
  const stopped = (filtered || !hits.length) && queue.length > 0 && byConversation.size < a.max_results;
  const older = stopped ? `Older messages were not checked for this. ${p.terms.length ? "Use narrower search words or dates" : "Add before:YYYY/MM/DD"} to reach them.` : undefined;
  const unknown = p.folder ? [] : [folders.junkemail ? "" : "Junk", folders.deleteditems ? "" : "Deleted Items"].filter(Boolean);
  const unmarked = unknown.length ? `Outlook did not say which folder is ${unknown.join(" or ")}, so mail from there may be listed here without a label.` : undefined;
  const note = [older, unchecked, unmarked].filter(Boolean).join(" ");
  return { account: ctx.alias, threads, ...(more ? { more: true } : {}), ...(note ? { note } : {}) };
}

// ---- reading

const CONVERSATION_MAX = 100;
// Graph serves about 4 requests at a time per mailbox; more than that invites throttling.
const PARALLEL = 4;

async function inBatches<T>(items: T[], fn: (item: T) => Promise<unknown>) {
  for (let i = 0; i < items.length; i += PARALLEL) await Promise.all(items.slice(i, i + PARALLEL).map(fn));
}

async function mapInBatches<T, R>(items: T[], fn: (item: T) => Promise<R>): Promise<R[]> {
  const out: R[] = [];
  for (let i = 0; i < items.length; i += PARALLEL) out.push(...(await Promise.all(items.slice(i, i + PARALLEL).map(fn))));
  return out;
}

/**
 * All messages of one conversation, oldest first, optionally limited to one folder. Throws rather than act on part of a long conversation.
 * `id` goes into an OData filter, which is why mailId in tools.ts refuses quote characters.
 */
async function conversation(g: GraphClient, id: string, select: string, folder?: keyof Folders, textBody = false): Promise<GMsg[]> {
  const path = folder ? `mailFolders/${folder}/messages` : "messages";
  const res = await g.request<List<GMsg>>("GET", path, { query: { $filter: `conversationId eq '${id}'`, $select: select, $top: CONVERSATION_MAX }, textBody });
  if (res["@odata.nextLink"]) throw new ToolError(`This conversation has more than ${CONVERSATION_MAX} messages, which is more than these tools handle.`);
  return (res.value ?? []).sort((x, y) => when(x) - when(y));
}

export async function getThread(ctx: ToolCtx, a: { thread_id: string; max_body_chars: number }) {
  const g = graph(ctx);
  // The last argument asks Graph for plain text bodies, so no HTML reaches the client.
  const msgs = await conversation(g, a.thread_id, THREAD_FIELDS, undefined, true);
  if (!msgs.length) throw new ToolError("Thread not found.");
  const folders = await g.folders();
  return {
    account: ctx.alias,
    thread_id: a.thread_id,
    messages: await mapInBatches(
      msgs, async (m) => {
        const text = (m.body?.content ?? "").trim();
        const atts = m.hasAttachments
          ? ((await g.request<List<{ id: string; name?: string; contentType?: string; size?: number; isInline?: boolean }>>("GET", `messages/${enc(m.id)}/attachments`, { query: { $select: "id,name,contentType,size,isInline" } })).value ?? [])
              // Inline images are left out of the attachment list.
              .filter((x) => !x.isInline)
              .map((x) => ({ attachment_id: x.id, filename: x.name ?? "", mime_type: x.contentType ?? "", size: x.size ?? 0 }))
          : [];
        return {
          message_id: m.id,
          rfc_message_id: m.internetMessageId ?? "",
          from: fmtAddress(m.from),
          to: fmtList(m.toRecipients),
          cc: fmtList(m.ccRecipients),
          subject: m.subject ?? "",
          date: m.receivedDateTime ?? "",
          labels: labelsOf(m, folders),
          attachments: atts,
          body: untrusted(ctx.alias, m.id, text.length > a.max_body_chars ? `${text.slice(0, a.max_body_chars)}\n[truncated, ${text.length} chars total]` : text),
        };
      },
    ),
  };
}

export async function getAttachment(ctx: ToolCtx, a: { message_id: string; attachment_id: string; as_text: boolean }) {
  const g = graph(ctx);
  const path = `messages/${enc(a.message_id)}/attachments/${enc(a.attachment_id)}`;
  // Size first, so a large attachment is refused before its bytes are downloaded.
  const meta = await g.request<{ size?: number }>("GET", path, { query: { $select: "id,size" } });
  if (typeof meta.size !== "number") throw new ToolError("Outlook did not say how large this attachment is, so it was not fetched.");
  if (meta.size > MAX_ATTACHMENT_BYTES) throw new ToolError(`Attachment is ${meta.size} bytes, over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
  const att = await g.request<{ "@odata.type"?: string; size?: number; contentBytes?: string }>("GET", path);
  if (att["@odata.type"] !== "#microsoft.graph.fileAttachment" || typeof att.contentBytes !== "string") throw new ToolError("Only file attachments can be fetched.");
  const bytes = fromB64(att.contentBytes);
  if (bytes.length > MAX_ATTACHMENT_BYTES) throw new ToolError(`Attachment is over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
  return a.as_text
    ? { account: ctx.alias, size: bytes.length, text: untrusted(ctx.alias, a.attachment_id, new TextDecoder().decode(bytes)) }
    : { account: ctx.alias, size: bytes.length, encoding: "base64", data: toB64(bytes) };
}

// Outlook categories stand in for Gmail labels; INBOX, UNREAD and STARRED map to the folder, read state and flag.
const SYSTEM = ["INBOX", "UNREAD", "STARRED"];

/** The names of the account's master categories, which stand in for the label list. */
async function categories(g: GraphClient, opts: { retryOnThrottle?: boolean } = {}): Promise<string[]> {
  const res = await g.request<List<{ displayName: string }>>("GET", "outlook/masterCategories", opts);
  return (res.value ?? []).map((c) => c.displayName);
}

export async function listLabels(ctx: ToolCtx) {
  const names = await categories(graph(ctx));
  return {
    account: ctx.alias,
    labels: [...SYSTEM.map((n) => ({ id: n, name: n, type: "system" })), ...names.map((n) => ({ id: n, name: n, type: "user" }))],
  };
}

// ---- organising: every message in the conversation is changed, as Gmail does for a thread.

/** Moves each message to a folder. Graph moves one message per call; the destination may be a well-known name such as archive. */
async function moveAll(g: GraphClient, msgs: GMsg[], destinationId: string) {
  await inBatches(msgs, (m) => g.request("POST", `messages/${enc(m.id)}/move`, { body: { destinationId } }));
}

/** Patches each message with what `body` returns. Returning null skips a message that needs no change. */
async function patchAll(g: GraphClient, msgs: GMsg[], body: (m: GMsg) => object | null) {
  await inBatches(msgs, async (m) => {
    const b = body(m);
    if (b) await g.request("PATCH", `messages/${enc(m.id)}`, { body: b });
  });
}

const done = (ctx: ToolCtx, id: string, added: string[], removed: string[]) => ({ account: ctx.alias, thread_id: id, added, removed });

/** Moves the conversation's messages from the Inbox to the Archive folder. Mail already elsewhere is left alone. */
export async function archive(ctx: ToolCtx, a: { thread_id: string }) {
  const g = graph(ctx);
  await moveAll(g, await conversation(g, a.thread_id, "id", "inbox"), "archive");
  return done(ctx, a.thread_id, [], ["INBOX"]);
}

export async function markRead(ctx: ToolCtx, a: { thread_id: string; read: boolean }) {
  const g = graph(ctx);
  const msgs = await conversation(g, a.thread_id, "id,isRead,receivedDateTime");
  await patchAll(g, msgs, (m) => (m.isRead === a.read ? null : { isRead: a.read }));
  return a.read ? done(ctx, a.thread_id, [], ["UNREAD"]) : done(ctx, a.thread_id, ["UNREAD"], []);
}

// Starring flags only the newest message, so Outlook's task list gets one entry; unstarring clears every flag.
export async function star(ctx: ToolCtx, a: { thread_id: string; starred: boolean }) {
  const g = graph(ctx);
  const msgs = (await conversation(g, a.thread_id, "id,flag,isDraft,receivedDateTime")).filter((m) => !m.isDraft);
  if (a.starred) {
    if (!msgs.length) throw new ToolError("Outlook cannot star a draft. Star it once it is sent or received.");
    const newest = msgs[msgs.length - 1];
    if (newest && newest.flag?.flagStatus !== "flagged") await patchAll(g, [newest], () => ({ flag: { flagStatus: "flagged" } }));
    return done(ctx, a.thread_id, ["STARRED"], []);
  }
  await patchAll(g, msgs, (m) => (m.flag?.flagStatus === "flagged" ? { flag: { flagStatus: "notFlagged" } } : null));
  return done(ctx, a.thread_id, [], ["STARRED"]);
}

/** Maps label names to existing category names, ignoring case. System names are skipped. An unknown name throws, as in Gmail. */
async function knownCategories(g: GraphClient, names: string[]): Promise<string[]> {
  const custom = names.filter((n) => !SYSTEM.includes(n.toUpperCase()));
  if (!custom.length) return [];
  const known = await categories(g);
  return custom.map((n) => {
    const hit = known.find((k) => k.toLowerCase() === n.toLowerCase());
    if (!hit) throw new ToolError(`Unknown label: ${n}. Use create_label first.`);
    return hit;
  });
}

export async function modifyLabels(ctx: ToolCtx, a: { thread_id: string; add: string[]; remove: string[] }) {
  const g = graph(ctx);
  const has = (list: string[], n: string) => list.some((x) => x.toUpperCase() === n);
  // These are folders or states in Outlook, not categories, so they cannot be set here.
  for (const n of [...a.add, ...a.remove]) refuseState(n, n, "Microsoft", "Outlook");
  const add = await knownCategories(g, a.add);
  const remove = await knownCategories(g, a.remove);
  const msgs = await conversation(g, a.thread_id, "id,isRead,flag,categories,isDraft,receivedDateTime,parentFolderId");
  // Deleted Items and Junk are not moved to the Inbox here. Checked first, so a refusal leaves nothing half done.
  let stuck: GMsg[] = [];
  const where = "in Deleted Items or Junk";
  const how = "Use untrash for Deleted Items; move Junk in Outlook.";
  if (has(a.add, "INBOX")) {
    const folders = await g.folders();
    stuck = msgs.filter((m) => !!m.parentFolderId && [folders.deleteditems, folders.junkemail].includes(m.parentFolderId));
    if (stuck.length && !msgs.some((m) => m.parentFolderId === folders.inbox || m.parentFolderId === folders.archive))
      throw new ToolError(`This thread is ${where}, so modify_labels cannot move it to the Inbox. ${how}`);
  }
  const lower = (s: string) => s.toLowerCase();
  await patchAll(g, msgs, (m) => {
    const body: Record<string, unknown> = {};
    if (add.length || remove.length) {
      const cur = m.categories ?? [];
      const next = [...cur.filter((c) => !remove.map(lower).includes(lower(c))), ...add.filter((c) => !cur.map(lower).includes(lower(c)))];
      if (next.length !== cur.length || next.some((c, i) => c !== cur[i])) body.categories = next;
    }
    if (has(a.add, "UNREAD") && m.isRead) body.isRead = false;
    if (has(a.remove, "UNREAD") && m.isRead === false) body.isRead = true;
    if (has(a.add, "STARRED") && !m.isDraft && m.flag?.flagStatus !== "flagged") body.flag = { flagStatus: "flagged" };
    if (has(a.remove, "STARRED") && m.flag?.flagStatus === "flagged") body.flag = { flagStatus: "notFlagged" };
    return Object.keys(body).length ? body : null;
  });
  // INBOX is a folder here. Removing it moves the inbox messages to Archive; adding it moves archived messages back.
  if (has(a.remove, "INBOX")) await moveAll(g, await conversation(g, a.thread_id, "id", "inbox"), "archive");
  if (has(a.add, "INBOX")) await moveAll(g, await conversation(g, a.thread_id, "id", "archive"), "inbox");
  const sys = (list: string[]) => list.filter((n) => SYSTEM.includes(n.toUpperCase())).map((n) => n.toUpperCase());
  const result = done(ctx, a.thread_id, [...sys(a.add), ...add], [...sys(a.remove), ...remove]);
  return stuck.length ? { ...result, note: `Messages ${where} were not moved. ${how}` } : result;
}

export async function createLabel(ctx: ToolCtx, a: { name: string }) {
  // Categories are addressed by name, so the name is returned as the id. A new category gets Outlook's first preset colour.
  const c = await graph(ctx).request<{ id: string; displayName: string }>("POST", "outlook/masterCategories", { body: { displayName: plain("name", a.name), color: "preset0" } });
  return { account: ctx.alias, id: c.displayName, name: c.displayName };
}

/** Moves the conversation to Deleted Items, skipping messages already there. */
export async function trash(ctx: ToolCtx, a: { thread_id: string }) {
  const g = graph(ctx);
  const folders = await g.folders();
  const msgs = (await conversation(g, a.thread_id, "id,parentFolderId,receivedDateTime")).filter((m) => m.parentFolderId !== folders.deleteditems);
  await moveAll(g, msgs, "deleteditems");
  return { account: ctx.alias, thread_id: a.thread_id, trashed: true };
}

export async function untrash(ctx: ToolCtx, a: { thread_id: string }) {
  const g = graph(ctx);
  const msgs = await conversation(g, a.thread_id, "id,isDraft", "deleteditems");
  if (msgs.some(m => typeof m.isDraft !== "boolean")) throw new ToolError("Outlook did not identify which messages are drafts. Nothing was restored.");
  await moveAll(g, msgs.filter((m) => m.isDraft), "drafts");
  await moveAll(g, msgs.filter((m) => !m.isDraft), "inbox");
  return { account: ctx.alias, thread_id: a.thread_id, trashed: false };
}

// ---- drafts

type DraftIn = { to?: string[]; cc?: string[]; bcc?: string[]; subject?: string; body?: string; html_body?: string; from?: string };

function draftBody(a: DraftIn): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  if (a.subject !== undefined) out.subject = plain("Subject", a.subject);
  // Graph keeps one body per message, so an HTML draft carries the HTML and Exchange derives the text part.
  if (a.html_body !== undefined) out.body = { contentType: "html", content: a.html_body };
  else if (a.body !== undefined) out.body = { contentType: "text", content: a.body };
  if (a.to !== undefined) out.toRecipients = recipients(a.to);
  if (a.cc !== undefined) out.ccRecipients = recipients(a.cc);
  if (a.bcc !== undefined) out.bccRecipients = recipients(a.bcc);
  if (a.from) out.from = recipient(a.from);
  return out;
}

/** Wraps plain text in <pre> with the HTML escaped, to join it to an HTML body. */
function textAsHtml(text: string): string {
  return text ? `<pre>${text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")}</pre>` : "";
}

/** Fetches a message and refuses unless it is a draft, so the draft tools cannot touch received mail. Not found and not a draft give the same error. */
async function draftOnly(g: GraphClient, id: string): Promise<GMsg> {
  let m: GMsg;
  try {
    m = await g.request<GMsg>("GET", `messages/${enc(id)}`, { query: { $select: "id,isDraft,conversationId" } });
  } catch (e) {
    if ((e as { status?: number }).status === 404) throw new ToolError("Draft not found.");
    throw e;
  }
  // Message ids and draft ids share one namespace in Outlook; refuse anything that is not a draft.
  if (!m.isDraft) throw new ToolError("Draft not found.");
  return m;
}

/** POST /me/messages creates a draft in the Drafts folder. Nothing is sent. */
export async function createDraft(ctx: ToolCtx, a: DraftIn & { to: string[]; subject: string; body: string }) {
  const d = await graph(ctx).request<GMsg>("POST", "messages", { body: draftBody(a) });
  return { account: ctx.alias, draft_id: d.id, thread_id: d.conversationId };
}

export async function replyDraft(ctx: ToolCtx, a: { thread_id: string; body: string; html_body?: string; reply_all: boolean }) {
  const g = graph(ctx);
  const sent = (await conversation(g, a.thread_id, "id,isDraft,receivedDateTime,from,replyTo,toRecipients,ccRecipients,parentFolderId,internetMessageId")).filter((m) => !m.isDraft);
  // A failed lookup does not stop the draft. The note says what could not be checked.
  const folders = await g.folders().catch(() => undefined);
  const binned = [folders?.junkemail, folders?.deleteditems].filter(Boolean);
  const kept = sent.filter((m) => !m.parentFolderId || !binned.includes(m.parentFolderId));
  const unchecked = binned.length < 2 ? "Could not check Junk and Deleted Items, so this may answer a message from there. Check the address before sending." : undefined;
  const noSent = folders?.sentitems ? undefined : "Could not check Sent Items, so this may answer your own mail from another address. Check the address before sending.";
  const skipped = kept.length === sent.length ? undefined
    : kept.length ? "Messages in Junk or Deleted Items were skipped when choosing who to reply to."
    : "The whole thread is in Junk or Deleted Items. Check the address before sending.";
  // Mail to oneself is also in the Inbox, as a copy with the same internet message id.
  const mine = new Set(sent.filter((m) => m.internetMessageId && m.parentFolderId && m.parentFolderId === folders?.sentitems).map((m) => m.internetMessageId));
  const addressOf = (r: Address) => (r.emailAddress?.address ?? "").trim();
  const target = await replyTarget<GMsg, Address>(kept.length ? kept : sent, { emailAddress: { address: ctx.email } }, a.reply_all, {
    parties: (m) => ({ from: m.from ? [m.from] : [], to: m.toRecipients ?? [], cc: m.ccRecipients ?? [], sent: mine.has(m.internetMessageId) || (!!m.parentFolderId && m.parentFolderId === folders?.sentitems) }),
    replyTo: (m) => m.replyTo ?? [],
    addressOf,
    textOf: (r) => (addressOf(r) ? fmtAddress(r) : r.emailAddress?.name?.trim() || NAMELESS),
    // Exchange may give a colleague as "/O=EXCHANGELABS/...", and takes it back.
    usable: (address) => address.includes("@") || /^\/o=/i.test(address),
  });
  const note = [unchecked, noSent, skipped, target.note].filter(Boolean).join(" ");
  // createReply sets In-Reply-To and References itself. It also picks recipients, and can pick the owner, so they are always set below.
  const action = `messages/${enc(target.message.id)}/${a.reply_all ? "createReplyAll" : "createReply"}`;
  const recipientsSet = { toRecipients: target.to, ccRecipients: target.cc };
  // Until this has worked the draft may be addressed to the wrong person, so a failure must not leave it there unsaid.
  const finish = async (id: string, body: object) => {
    try {
      await g.request("PATCH", `messages/${enc(id)}`, { body });
    } catch (e) {
      await g.request("DELETE", `messages/${enc(id)}`).catch(() => {
        const why = e instanceof GraphError || e instanceof ToolError ? `: ${e.message}` : ".";
        throw new ToolError(`A draft with the wrong recipients is in Drafts and could not be deleted. Delete it in Outlook. The recipients could not be set${why}`, { cause: e });
      });
      throw e;
    }
  };
  let d: GMsg;
  if (a.html_body === undefined) {
    d = await g.request<GMsg>("POST", action, { body: { comment: a.body } });
    await finish(d.id, recipientsSet);
  } else {
    // A comment is plain text. Create the reply empty, then put the HTML above the quoted original Exchange added.
    d = await g.request<GMsg>("POST", action, { body: {} });
    const quoted = d.body?.contentType?.toLowerCase() === "html" ? d.body.content ?? "" : textAsHtml(d.body?.content ?? "");
    const content = /<body[^>]*>/i.test(quoted) ? quoted.replace(/<body[^>]*>/i, (tag) => `${tag}${a.html_body}`) : `${a.html_body}${quoted}`;
    await finish(d.id, { body: { contentType: "html", content }, ...recipientsSet });
  }
  return { account: ctx.alias, draft_id: d.id, thread_id: d.conversationId ?? a.thread_id, to: target.to.map(addressOf), cc: target.cc.map(addressOf), ...(target.warning ? { recipient_warning: target.warning } : {}), ...(note ? { note } : {}) };
}

/** createForward builds a draft that quotes the original, with `body` as the comment above it. */
export async function forwardDraft(ctx: ToolCtx, a: { message_id: string; to: string[]; body: string }) {
  const g = graph(ctx);
  const d = await g.request<GMsg>("POST", `messages/${enc(a.message_id)}/createForward`, {
    body: { toRecipients: recipients(a.to), ...(a.body ? { comment: a.body } : {}) },
  });
  const result = { account: ctx.alias, draft_id: d.id, thread_id: d.conversationId };
  if (!d.hasAttachments) return result;
  // The draft exists by now, so a failed lookup must not fail the call: trying again would write a second draft.
  try {
    const list = await g.request<List<{ name?: string; isInline?: boolean }>>("GET", `messages/${enc(d.id)}/attachments`, { query: { $select: "name,isInline" } });
    return { ...result, attachments: (list.value ?? []).filter((x) => !x.isInline).map((x) => x.name ?? "") };
  } catch {
    return { ...result, note: "The original's attachments are on the draft but could not be listed; check them before sending." };
  }
}

export async function updateDraft(ctx: ToolCtx, a: DraftIn & { draft_id: string; body: string }) {
  const g = graph(ctx);
  const cur = await draftOnly(g, a.draft_id);
  // The sender of an existing draft is not changed on update.
  const d = await g.request<GMsg>("PATCH", `messages/${enc(a.draft_id)}`, { body: draftBody({ ...a, from: undefined }) });
  return { account: ctx.alias, draft_id: d.id ?? a.draft_id, thread_id: d.conversationId ?? cur.conversationId };
}

export async function deleteDraft(ctx: ToolCtx, a: { draft_id: string }) {
  const g = graph(ctx);
  await draftOnly(g, a.draft_id);
  await g.request("DELETE", `messages/${enc(a.draft_id)}`);
  return { account: ctx.alias, draft_id: a.draft_id, deleted: true };
}

const SEND_UNKNOWN = "The mail may have been sent. Check Sent before trying again.";

/**
 * What to report when the send call of Google or Microsoft fails. A refusal means nothing went. A server error, a timeout
 * or a lost answer leaves that unknown, so the message says to check.
 */
export function sendFailure(e: unknown): unknown {
  const warned = (message: string) => `${message.replace(/\.$/, "")}. ${SEND_UNKNOWN}`;
  // The provider client may have given the warning already.
  const done = (x: Error & { status: number }) => x.status < 500 || x.message.includes(SEND_UNKNOWN);
  if (e instanceof GraphError) return done(e) ? e : new GraphError(e.status, warned(e.message));
  if (e instanceof GmailError) return done(e) ? e : new GmailError(e.status, warned(e.message));
  if (e instanceof ToolError || e instanceof ReauthRequired || e instanceof GoogleAuthError || e instanceof MicrosoftAuthError) return e;
  return new ToolError(SEND_UNKNOWN);
}

/** Send answers with no body, so the draft id is reported as message_id. */
export async function sendDraft(ctx: ToolCtx, a: { draft_id: string }) {
  const g = graph(ctx);
  const cur = await draftOnly(g, a.draft_id);
  await g.request("POST", `messages/${enc(a.draft_id)}/send`).catch((e) => {
    throw sendFailure(e);
  });
  return { account: ctx.alias, message_id: a.draft_id, thread_id: cur.conversationId, sent: true };
}

// ---- settings: Outlook inbox rules stand in for Gmail filters.

export async function listFilters(ctx: ToolCtx) {
  const res = await graph(ctx).request<List<unknown>>("GET", "mailFolders/inbox/messageRules");
  return { account: ctx.alias, rules: res.value ?? [] };
}

export async function createFilter(ctx: ToolCtx, a: { from?: string; to?: string; subject?: string; query?: string; add_label?: string; archive: boolean; mark_read: boolean }) {
  const g = graph(ctx);
  const conditions: Record<string, unknown> = {};
  if (a.from) conditions.fromAddresses = [recipient(a.from)];
  if (a.to) conditions.sentToAddresses = [recipient(a.to)];
  if (a.subject) conditions.subjectContains = [plain("subject", a.subject)];
  // Gmail's free text query is only approximated: it becomes a body or subject contains condition.
  if (a.query) conditions.bodyOrSubjectContains = [plain("query", a.query)];
  if (!Object.keys(conditions).length) throw new ToolError("Give at least one of from, to, subject, query.");
  // A rule cannot set these, and without a category to assign it would be saved doing nothing.
  if (a.add_label && SYSTEM.includes(a.add_label.toUpperCase()))
    throw new ToolError(`${a.add_label} cannot be set by an inbox rule on a Microsoft account. Use a category name, or archive or mark_read.`);
  const actions: Record<string, unknown> = {};
  if (a.add_label) actions.assignCategories = await knownCategories(g, [a.add_label]);
  if (a.archive) {
    // A rule's moveToFolder takes a folder id, so the Archive id is looked up.
    const folders = await g.folders();
    if (!folders.archive) throw new ToolError("This mailbox has no Archive folder for the rule to move mail to.");
    actions.moveToFolder = folders.archive;
  }
  if (a.mark_read) actions.markAsRead = true;
  if (!Object.keys(actions).length) throw new ToolError("Give at least one of add_label, archive, mark_read.");
  // Outlook rules need a display name, so one is built from the conditions and cut to 200 characters.
  const name = ["from", "to", "subject", "query"].filter((k) => a[k as "from"]).map((k) => `${k} ${a[k as "from"]}`).join(", ").slice(0, 200);
  const r = await g.request<{ id: string }>("POST", "mailFolders/inbox/messageRules", { body: { displayName: name, sequence: 1, isEnabled: true, conditions, actions } });
  return { account: ctx.alias, filter_id: r.id };
}

export async function checkNewMail(): Promise<never> {
  throw new ToolError("check_new_mail is answered by the hub");
}
