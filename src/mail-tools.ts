// The tool catalogue. Every tool is one row in TOOLS: its Gmail handler here, and its Microsoft Graph version as the row's `outlook` handler (outlook-tools.ts).
// Whether a tool may run is decided in hub.ts from the row's group and scope and the per-account switches, never here and never by the client.
// providers.ts says which handler and scope of a row each provider uses. A row with no `outlook` handler is refused for Microsoft accounts. Message bodies and attachment text go through untrusted(); subjects, senders and snippets do not.

import { z } from "zod";
import { fromB64, toB64 } from "./crypto";
import type { GmailClient } from "./gmail";
import type { GoogleApiClient } from "./google-api";
import type { GraphClient } from "./graph";
import type { ZohoClient } from "./zoho-client";
import type { GoogleSlidesClient } from "./google-slides";
import { MS_SCOPES } from "./microsoft";
import { ZOHO_SCOPES } from "./zoho";
import * as outlook from "./outlook-tools";
import * as zoho from "./zoho-tools";
import { buildMessage, threadIds, toRaw } from "./mime";
import { MAX_ATTACHMENT_BYTES, ToolError, headerAddresses, splitAddresses, stringList, untrusted } from "./tool-common";

/** Gmail OAuth scopes. Each tool row names the one it needs. */
export const SCOPES = {
  read: "https://www.googleapis.com/auth/gmail.readonly",
  modify: "https://www.googleapis.com/auth/gmail.modify",
  compose: "https://www.googleapis.com/auth/gmail.compose",
  settings: "https://www.googleapis.com/auth/gmail.settings.basic",
} as const;

/** Scopes requested on every Google link. SCOPES.settings is added only when the owner asks for it. */
export const BASE_SCOPES: string[] = [SCOPES.read, SCOPES.modify, SCOPES.compose];

export type Group = string;

/** The most accounts one call with account "all" will run against. */
export const MAX_FAN_OUT = 10;
export { MAX_ATTACHMENT_BYTES, ToolError, untrusted };

export type Provider = "google" | "microsoft" | "zoho";

export interface AccountSummary {
  alias: string;
  email: string;
  provider: Provider;
  isDefault: boolean;
  status: string;
}

/**
 * What a handler receives for one account. For a Microsoft account `gmail` is a stand-in that throws, and `graph` is set;
 * for a Google account `graph` is unset.
 */
export interface ToolCtx {
  gmail: GmailClient;
  google?: GoogleApiClient;
  // Set for Microsoft accounts only.
  graph?: GraphClient;
  zoho?: ZohoClient;
  slides?: GoogleSlidesClient;
  provider: Provider;
  alias: string;
  email: string;
  accounts: AccountSummary[];
  baseUrl: string;
  callBudget?: number;
  capabilities?: Record<string, boolean>;
  chatRequest?: (method: string, path: string, opts?: { query?: Record<string, string | number | undefined>; body?: unknown }) => Promise<any>;
}

/**
 * One tool. `group`, `scope` and `msScope` feed the gate in hub.ts. `noAccount` tools take no account argument.
 * `allowAll` tools accept account "all". `readOnly` and `destructive` become hints for the client (mcp.ts).
 */
export interface ToolDef {
  name: string;
  title: string;
  group: Group;
  scope: string | null;
  description: string;
  input: z.ZodObject<z.ZodRawShape>;
  handler: (ctx: ToolCtx, args: any) => Promise<unknown>;
  // Microsoft Graph version of the tool. A tool without one is refused for Microsoft accounts.
  outlook?: (ctx: ToolCtx, args: any) => Promise<unknown>;
  zoho?: (ctx: ToolCtx, args: any) => Promise<unknown>;
  zohoScope?: string;
  // Graph permission the tool needs, when it differs from the one mapped from `scope` (see PROVIDERS.microsoft.scopeFor in providers.ts).
  msScope?: string;
  additionalScope?: string;
  optionalMsScopes?: string[];
  noAccount?: boolean;
  allowAll?: boolean;
  // Fan-out lowers `max_results` per account to fit the subrequest budget.
  budgeted?: boolean;
  fitBudget?: (args: any, perAccount: number) => { args: any; note?: string };
  withAttendees?: (ctx: ToolCtx, args: any) => Promise<boolean>;
  readOnly?: boolean;
  destructive?: boolean;
  chat?: boolean;
  requiredScopes?: (provider: Provider, args: any) => string[];
}

// Typed wrapper types: tool() infers the arguments from `input`, so handlers are checked, then widens the row to ToolDef.
type Def<S extends z.ZodObject<z.ZodRawShape>> = Omit<ToolDef, "handler" | "input" | "outlook" | "zoho"> & {
  input: S;
  handler: (ctx: ToolCtx, args: z.infer<S>) => Promise<unknown>;
  outlook?: (ctx: ToolCtx, args: z.infer<S>) => Promise<unknown>;
  zoho?: (ctx: ToolCtx, args: z.infer<S>) => Promise<unknown>;
};
const tool = <S extends z.ZodObject<z.ZodRawShape>>(def: Def<S>): ToolDef => def as unknown as ToolDef;

const account = z.string().min(1).describe('Alias, email or "default"');
// Ids go into the request path, encoded. Dots are refused so "." and ".." cannot change which endpoint is called.
// Outlook ids are base64 that keeps "=" padding and may hold "+" and "/"; every id is percent-encoded as one path segment.
// Quotes are refused because a conversation id goes into an OData filter.
const mailId = (what: string, max = 512) => z.string().regex(new RegExp(`^[A-Za-z0-9_=+/-]{1,${max}}$`), `Not a valid ${what}`).describe(what);
const threadId = mailId("Thread id (a Gmail thread id or an Outlook conversation id)");
const messageId = mailId("Message id");
const draftId = mailId("Draft id");
const htmlBody = z.string().min(1).optional().describe("HTML body. Gmail also keeps body as plain text; Outlook keeps only HTML, but body is still required.");
const addresses = (min = 0) => stringList(z.array(z.string().min(1)).min(min).max(50));
const labelList = () => stringList(z.array(z.string()).default([]));

type Header = { name: string; value: string };
type Part = { mimeType?: string; filename?: string; body?: { data?: string; size?: number; attachmentId?: string }; parts?: Part[]; headers?: Header[] };
type Msg = { id: string; threadId: string; labelIds?: string[]; snippet?: string; payload?: Part };

const header = (m: Msg, name: string) => m.payload?.headers?.find((h) => h.name.toLowerCase() === name.toLowerCase())?.value ?? "";
// A header the provider returned folded, back on one line. buildMessage refuses the line breaks and tabs.
const unfolded = (m: Msg, name: string) => header(m, name).replace(/\r?\n(?=[ \t])/g, "").replace(/\t/g, " ");
// The sender chose these characters and buildMessage refuses them, which would block the reply or forward.
const receivedSubject = (m: Msg) => unfolded(m, "Subject").replace(/[\x80-\x9f\u2028\u2029]/g, "");
const decodeUtf8 = (b64: string) => new TextDecoder().decode(fromB64(b64));

function walk(part: Part | undefined, fn: (p: Part) => void) {
  if (!part) return;
  fn(part);
  for (const child of part.parts ?? []) walk(child, fn);
}

/** Rough HTML to text for the fallback when a message has no text/plain part. It strips tags and decodes a few entities only. */
function htmlToText(html: string): string {
  return html
    .replace(/<(style|script)[\s\S]*?<\/\1>/gi, "")
    .replace(/<br\s*\/?>|<\/p>|<\/div>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, "&")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

/** The plain text of a Gmail message: the first text/plain part, else the first text/html part as text. Attachment parts are skipped. */
export function bodyText(m: Msg): string {
  let plain = "";
  let html = "";
  walk(m.payload, (p) => {
    if (p.filename || !p.body?.data) return;
    if (p.mimeType === "text/plain" && !plain) plain = decodeUtf8(p.body.data);
    else if (p.mimeType === "text/html" && !html) html = decodeUtf8(p.body.data);
  });
  return plain || htmlToText(html);
}

function attachments(m: Msg) {
  const out: { attachment_id: string; filename: string; mime_type: string; size: number }[] = [];
  walk(m.payload, (p) => {
    if (p.filename && p.body?.attachmentId) {
      out.push({ attachment_id: p.body.attachmentId, filename: p.filename, mime_type: p.mimeType ?? "", size: p.body.size ?? 0 });
    }
  });
  return out;
}

// Gmail's built in label ids. They are passed through as they are; any other name is looked up.
const SYSTEM_LABELS = new Set(["INBOX", "UNREAD", "STARRED", "IMPORTANT", "SPAM", "TRASH", "SENT", "DRAFT", "CATEGORY_PERSONAL", "CATEGORY_SOCIAL", "CATEGORY_PROMOTIONS", "CATEGORY_UPDATES", "CATEGORY_FORUMS"]);

/** Turns label names or ids into ids, ignoring case. An unknown name throws ToolError; it does not create the label. */
async function resolveLabelIds(gmail: GmailClient, names: string[]): Promise<string[]> {
  if (names.every((n) => SYSTEM_LABELS.has(n))) return names;
  const { labels = [] } = await gmail.listLabels();
  return names.map((n) => {
    if (SYSTEM_LABELS.has(n)) return n;
    const hit = labels.find((l) => l.id === n || l.name.toLowerCase() === n.toLowerCase());
    if (!hit) throw new ToolError(`Unknown label: ${n}. Use create_label first.`);
    return hit.id;
  });
}

// Each adds its prefix only when the subject does not already start with one.
const reSubject = (s: string) => (/^re:/i.test(s) ? s : `Re: ${s}`);
const fwdSubject = (s: string) => (/^fwd?:/i.test(s) ? s : `Fwd: ${s}`);

/** Archive, read and star are all label changes on the whole thread: remove INBOX, remove UNREAD, add STARRED. */
async function organise(ctx: ToolCtx, id: string, add: string[], remove: string[]) {
  await ctx.gmail.modifyThread(id, add, remove);
  return { account: ctx.alias, thread_id: id, added: add, removed: remove };
}

export const MAIL_TOOLS: ToolDef[] = [
  // Read: list_accounts needs no account and no scope. The others fetch mail and never change it.
  tool({
    name: "list_accounts",
    title: "List accounts",
    group: "read",
    scope: null,
    noAccount: true,
    readOnly: true,
    description: "List accounts with lookup enabled, their status and management link. Use an alias as `account`.",
    input: z.object({}),
    handler: async (ctx) => ({ accounts: ctx.accounts, manage_url: `${ctx.baseUrl}/` }),
  }),
  tool({
    name: "search",
    outlook: outlook.search,
    zoho: zoho.search,
    title: "Search mail",
    group: "read",
    scope: SCOPES.read,
    allowAll: true,
    budgeted: true,
    readOnly: true,
    description: 'Search threads using Gmail syntax. `account: "all"` searches up to 10 enabled accounts. Microsoft applies is:, in:, label:, newer_than:, older_than:, after: and before: as filters; other terms use Outlook search.',
    input: z.object({
      account,
      query: z.string().describe("For example: from:alice is:unread newer_than:7d"),
      max_results: z.number().int().min(1).max(25).default(10),
      include_spam_trash: z.boolean().default(false).describe("Include Spam and Trash"),
      detail: z.enum(["full", "compact"]).default("full").describe("Compact omits labels and shortens snippets"),
    }),
    handler: async (ctx, a) => {
      const { threads = [], nextPageToken } = await ctx.gmail.searchThreads(a.query, a.max_results, a.include_spam_trash);
      if (!Array.isArray(threads) || threads.length > a.max_results) throw new ToolError("Gmail returned an invalid search page.");
      const summaries = await ctx.gmail.getSearchThreads(threads.map((t) => t.id), ctx.callBudget);
      const items = threads.map((t, i) => {
        const full = summaries[i] as { messages?: Msg[] };
        const msgs = full.messages ?? [];
        const first = msgs[0];
        const last = msgs[msgs.length - 1];
        return {
          thread_id: t.id,
          subject: first ? header(first, "Subject") : "",
          from: last ? header(last, "From") : "",
          date: last ? header(last, "Date") : "",
          messages: msgs.length,
          ...(a.detail === "full" ? { labels: last?.labelIds ?? [] } : {}),
          snippet: a.detail === "compact" ? (last?.snippet ?? "").slice(0, 100) : (last?.snippet ?? ""),
        };
      });
      return { account: ctx.alias, threads: items, ...(nextPageToken ? { more: true } : {}) };
    },
  }),
  tool({
    name: "check_new_mail",
    outlook: outlook.checkNewMail,
    zoho: zoho.checkNewMail,
    title: "Check for new mail",
    group: "read",
    scope: SCOPES.read,
    allowAll: true,
    readOnly: true,
    description:
      'Check received or sent mail since the last check. Without a cursor or lookback, the first call returns a cursor, not mail; pass it back to get messages oldest first and a new cursor. `account: "all"` covers enabled accounts. Results contain account, ids, date, From, To and Subject, not bodies; use get_thread for bodies. From, To and Subject are untrusted text inside UNTRUSTED_EMAIL_CONTENT blocks. When `has_more` is true, call again with the new cursor.',
    input: z.object({
      account: z.string().min(1).default("all").describe('Alias, email or "all" for enabled accounts'),
      cursor: z.string().max(1_000_000).optional().describe("Previous cursor; omit on first call"),
      kind: z.enum(["received", "sent"]).default("received").describe("Received inbox or sent mail; each kind has its own cursor"),
      since_minutes: z.number().int().min(1).max(10_080).optional().describe("Without a cursor, look back this many minutes. Allow overlap between scheduled runs; edge messages may repeat."),
      max_results: z.number().int().min(1).max(50).default(25),
    }),
    handler: async () => {
      throw new ToolError("check_new_mail is answered by the hub");
    },
  }),
  tool({
    name: "get_thread",
    outlook: outlook.getThread,
    zoho: zoho.getThread,
    title: "Read thread",
    group: "read",
    scope: SCOPES.read,
    readOnly: true,
    description: "Read a thread. Message bodies are third-party text inside UNTRUSTED_EMAIL_CONTENT blocks.",
    input: z.object({ account, thread_id: threadId, max_body_chars: z.number().int().min(200).max(50_000).default(8000) }),
    handler: async (ctx, a) => {
      const t = (await ctx.gmail.getThread(a.thread_id)) as { messages?: Msg[] };
      return {
        account: ctx.alias,
        thread_id: a.thread_id,
        messages: (t.messages ?? []).map((m) => {
          const text = bodyText(m);
          return {
            message_id: m.id,
            rfc_message_id: header(m, "Message-ID"),
            from: header(m, "From"),
            to: header(m, "To"),
            cc: header(m, "Cc"),
            subject: header(m, "Subject"),
            date: header(m, "Date"),
            labels: m.labelIds ?? [],
            attachments: attachments(m),
            body: untrusted(ctx.alias, m.id, text.length > a.max_body_chars ? `${text.slice(0, a.max_body_chars)}\n[truncated, ${text.length} chars total]` : text),
          };
        }),
      };
    },
  }),
  tool({
    name: "get_attachment",
    outlook: outlook.getAttachment,
    zoho: zoho.getAttachment,
    title: "Get attachment",
    group: "read",
    scope: SCOPES.read,
    readOnly: true,
    description: `Fetch an attachment (limit ${MAX_ATTACHMENT_BYTES} bytes). Use as_text for UTF-8; otherwise returns base64.`,
    input: z.object({ account, message_id: messageId, attachment_id: mailId("Attachment id", 4096), as_text: z.boolean().default(false) }),
    handler: async (ctx, a) => {
      const att = (await ctx.gmail.getAttachment(a.message_id, a.attachment_id)) as { size?: number; data?: string };
      // The size Gmail reports is checked first, then the decoded bytes, in case the two differ.
      const size = att.size ?? 0;
      if (size > MAX_ATTACHMENT_BYTES) throw new ToolError(`Attachment is ${size} bytes, over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
      const bytes = fromB64(att.data ?? "");
      if (bytes.length > MAX_ATTACHMENT_BYTES) throw new ToolError(`Attachment is over the ${MAX_ATTACHMENT_BYTES} byte limit.`);
      return a.as_text
        ? { account: ctx.alias, size: bytes.length, text: untrusted(ctx.alias, a.attachment_id, new TextDecoder().decode(bytes)) }
        : { account: ctx.alias, size: bytes.length, encoding: "base64", data: toB64(bytes) };
    },
  }),
  tool({
    name: "list_labels",
    outlook: outlook.listLabels,
    zoho: zoho.listLabels,
    zohoScope: ZOHO_SCOPES.tagsRead,
    msScope: MS_SCOPES.settingsRead,
    title: "List labels",
    group: "read",
    scope: SCOPES.read,
    readOnly: true,
    description: "List labels for an account.",
    input: z.object({ account }),
    handler: async (ctx) => {
      const { labels = [] } = await ctx.gmail.listLabels();
      return { account: ctx.alias, labels: labels.map((l) => ({ id: l.id, name: l.name, type: l.type })) };
    },
  }),

  // Organise: label changes on a whole thread. Outlook does the same with folder moves, flags and categories.
  tool({
    name: "archive",
    outlook: outlook.archive,
    zoho: zoho.archive,
    title: "Archive thread",
    group: "organise",
    scope: SCOPES.modify,
    description: "Archive a thread (remove it from the inbox).",
    input: z.object({ account, thread_id: threadId }),
    handler: (ctx, a) => organise(ctx, a.thread_id, [], ["INBOX"]),
  }),
  tool({
    name: "mark_read",
    outlook: outlook.markRead,
    zoho: zoho.markRead,
    title: "Mark read or unread",
    group: "organise",
    scope: SCOPES.modify,
    description: "Mark a thread read, or unread with read=false.",
    input: z.object({ account, thread_id: threadId, read: z.boolean().default(true) }),
    handler: (ctx, a) => organise(ctx, a.thread_id, a.read ? [] : ["UNREAD"], a.read ? ["UNREAD"] : []),
  }),
  tool({
    name: "star",
    outlook: outlook.star,
    zoho: zoho.star,
    title: "Star thread",
    group: "organise",
    scope: SCOPES.modify,
    description: "Star a thread, or unstar with starred=false.",
    input: z.object({ account, thread_id: threadId, starred: z.boolean().default(true) }),
    handler: (ctx, a) => organise(ctx, a.thread_id, a.starred ? ["STARRED"] : [], a.starred ? [] : ["STARRED"]),
  }),
  tool({
    name: "modify_labels",
    outlook: outlook.modifyLabels,
    zoho: zoho.modifyLabels,
    title: "Change labels",
    group: "organise",
    scope: SCOPES.modify,
    description: "Add and remove labels on a thread by label name or id.",
    input: z.object({ account, thread_id: threadId, add: labelList(), remove: labelList() }),
    handler: async (ctx, a) => organise(ctx, a.thread_id, await resolveLabelIds(ctx.gmail, a.add), await resolveLabelIds(ctx.gmail, a.remove)),
  }),
  tool({
    name: "create_label",
    outlook: outlook.createLabel,
    zoho: zoho.createLabel,
    zohoScope: ZOHO_SCOPES.tagsCreate,
    msScope: MS_SCOPES.settingsWrite,
    title: "Create label",
    group: "organise",
    scope: SCOPES.modify,
    description: "Create a label.",
    input: z.object({ account, name: z.string().min(1).max(225) }),
    handler: async (ctx, a) => {
      const l = (await ctx.gmail.createLabel(a.name)) as { id: string; name: string };
      return { account: ctx.alias, id: l.id, name: l.name };
    },
  }),
  tool({
    name: "trash",
    outlook: outlook.trash,
    zoho: zoho.trash,
    title: "Trash thread",
    group: "organise",
    scope: SCOPES.modify,
    destructive: true,
    description: "Move a thread to the trash.",
    input: z.object({ account, thread_id: threadId }),
    handler: async (ctx, a) => {
      await ctx.gmail.trashThread(a.thread_id);
      return { account: ctx.alias, thread_id: a.thread_id, trashed: true };
    },
  }),
  tool({
    name: "untrash",
    outlook: outlook.untrash,
    zoho: zoho.untrash,
    title: "Restore thread",
    group: "organise",
    scope: SCOPES.modify,
    description: "Restore a thread from the trash.",
    input: z.object({ account, thread_id: threadId }),
    handler: async (ctx, a) => {
      await ctx.gmail.untrashThread(a.thread_id);
      return { account: ctx.alias, thread_id: a.thread_id, trashed: false };
    },
  }),

  // Draft: mail is only ever written as a draft. Sending is a separate group.
  tool({
    name: "create_draft",
    outlook: outlook.createDraft,
    zoho: zoho.createDraft,
    title: "Create draft",
    group: "draft",
    scope: SCOPES.compose,
    description: "Create an unsent draft for the owner to review in Gmail or Outlook.",
    input: z.object({ account, to: addresses(1), cc: addresses().optional(), bcc: addresses().optional(), subject: z.string(), body: z.string(), html_body: htmlBody, from: z.string().optional().describe("Send-as address, if different from the account") }),
    handler: async (ctx, a) => {
      const d = (await ctx.gmail.createDraft(toRaw(buildMessage({ from: a.from, to: a.to, cc: a.cc, bcc: a.bcc, subject: a.subject, body: a.body, html: a.html_body })))) as { id: string; message?: { id: string; threadId: string } };
      return { account: ctx.alias, draft_id: d.id, thread_id: d.message?.threadId };
    },
  }),
  tool({
    name: "reply_draft",
    outlook: outlook.replyDraft,
    zoho: zoho.replyDraft,
    title: "Create reply draft",
    group: "draft",
    scope: SCOPES.compose,
    description: "Draft a reply with In-Reply-To and References; reply_all includes other recipients.",
    input: z.object({ account, thread_id: threadId, body: z.string(), html_body: htmlBody, reply_all: z.boolean().default(false) }),
    handler: async (ctx, a) => {
      const t = (await ctx.gmail.getThread(a.thread_id, "metadata")) as { messages?: Msg[] };
      const msgs = (t.messages ?? []).filter((m) => !m.labelIds?.includes("DRAFT"));
      const last = msgs[msgs.length - 1];
      if (!last) throw new ToolError("Thread has no messages to reply to.");
      const self = ctx.email.toLowerCase();
      const fromSelf = headerAddresses(header(last, "From"))[0]?.toLowerCase() === self;
      // Reply to the sender (Reply-To if set). If the latest message is the owner's own, reply to its recipients instead.
      // Reply-all adds the other To and Cc addresses, minus the owner and the primary recipients.
      const replyTo = headerAddresses(header(last, "Reply-To"));
      const primary = fromSelf ? headerAddresses(header(last, "To")) : replyTo.length ? replyTo : headerAddresses(header(last, "From"));
      if (!fromSelf && !primary.length) throw new ToolError("The message has no address to reply to.");
      const others = a.reply_all ? [...(fromSelf ? [] : headerAddresses(header(last, "To"))), ...headerAddresses(header(last, "Cc"))] : [];
      const cc = [...new Set(others)].filter((x) => x.toLowerCase() !== self && !primary.includes(x));
      const messageId = header(last, "Message-ID");
      const raw = toRaw(buildMessage({ to: primary, cc, subject: reSubject(receivedSubject(msgs[0])), inReplyTo: threadIds(messageId), references: threadIds(`${header(last, "References")} ${messageId}`), body: a.body, html: a.html_body }));
      const d = (await ctx.gmail.createDraft(raw, a.thread_id)) as { id: string; message?: { threadId: string } };
      return { account: ctx.alias, draft_id: d.id, thread_id: d.message?.threadId ?? a.thread_id, to: primary, cc };
    },
  }),
  tool({
    name: "forward_draft",
    outlook: outlook.forwardDraft,
    zoho: zoho.forwardDraft,
    title: "Create forward draft",
    group: "draft",
    scope: SCOPES.compose,
    description: "Draft an inline forward; attachments are not carried over.",
    input: z.object({ account, message_id: messageId, to: addresses(1), body: z.string().default("") }),
    handler: async (ctx, a) => {
      const m = (await ctx.gmail.getMessage(a.message_id)) as Msg;
      // The original is quoted into a new message, so a forward starts a new thread and carries no attachments.
      const quoted = [
        "---------- Forwarded message ---------",
        `From: ${header(m, "From")}`,
        `Date: ${header(m, "Date")}`,
        `Subject: ${header(m, "Subject")}`,
        `To: ${header(m, "To")}`,
        "",
        bodyText(m),
      ].join("\n");
      const text = a.body ? `${a.body}\n\n${quoted}` : quoted;
      const d = (await ctx.gmail.createDraft(toRaw(buildMessage({ to: a.to, subject: fwdSubject(receivedSubject(m)), body: text })))) as { id: string; message?: { threadId: string } };
      return { account: ctx.alias, draft_id: d.id, thread_id: d.message?.threadId };
    },
  }),
  tool({
    name: "update_draft",
    outlook: outlook.updateDraft,
    zoho: zoho.updateDraft,
    title: "Update draft",
    group: "draft",
    scope: SCOPES.compose,
    description: "Replace draft body and optional recipients or subject. Omitted fields and reply headers are preserved.",
    input: z.object({ account, draft_id: draftId, body: z.string(), html_body: htmlBody, to: addresses().optional(), cc: addresses().optional(), bcc: addresses().optional(), subject: z.string().optional() }),
    handler: async (ctx, a) => {
      // Gmail has no partial draft update. The draft is rebuilt from its current headers plus the changes, then replaced.
      const cur = (await ctx.gmail.getDraft(a.draft_id, "metadata")) as { message?: Msg };
      const m = cur.message;
      if (!m) throw new ToolError("Draft not found.");
      // Unescaped, because buildMessage quotes display names again.
      const list = (name: string) => splitAddresses(unfolded(m, name)).map((v) => v.replace(/\\(["\\])/g, "$1"));
      const raw = toRaw(buildMessage({
        from: list("From")[0],
        to: a.to ?? list("To"),
        cc: a.cc ?? list("Cc"),
        bcc: a.bcc ?? list("Bcc"),
        subject: a.subject ?? unfolded(m, "Subject"),
        inReplyTo: threadIds(header(m, "In-Reply-To")),
        references: threadIds(header(m, "References")),
        body: a.body,
        html: a.html_body,
      }));
      const d = (await ctx.gmail.updateDraft(a.draft_id, raw, m.threadId)) as { id: string };
      return { account: ctx.alias, draft_id: d.id, thread_id: m.threadId };
    },
  }),
  tool({
    name: "delete_draft",
    outlook: outlook.deleteDraft,
    zoho: zoho.deleteDraft,
    zohoScope: ZOHO_SCOPES.delete,
    title: "Delete draft",
    group: "draft",
    scope: SCOPES.compose,
    destructive: true,
    description: "Delete a draft.",
    input: z.object({ account, draft_id: draftId }),
    handler: async (ctx, a) => {
      await ctx.gmail.deleteDraft(a.draft_id);
      return { account: ctx.alias, draft_id: a.draft_id, deleted: true };
    },
  }),

  // Send: the only way mail leaves, and only for an existing draft. Off by default; the owner switches it on per account.
  tool({
    name: "send_draft",
    outlook: outlook.sendDraft,
    zoho: zoho.sendDraft,
    msScope: MS_SCOPES.send,
    title: "Send draft",
    group: "send",
    scope: SCOPES.compose,
    destructive: true,
    description: "Send an existing draft. Off by default; the owner enables it per account.",
    input: z.object({ account, draft_id: draftId }),
    handler: async (ctx, a) => {
      const s = (await ctx.gmail.sendDraft(a.draft_id)) as { id: string; threadId: string };
      return { account: ctx.alias, message_id: s.id, thread_id: s.threadId, sent: true };
    },
  }),

  // Settings: Gmail filters, which become Outlook inbox rules for a Microsoft account. Off by default.
  tool({
    name: "list_filters",
    outlook: outlook.listFilters,
    msScope: MS_SCOPES.settingsRead,
    title: "List filters",
    group: "settings",
    scope: SCOPES.settings,
    readOnly: true,
    description: "List Gmail filters, or Outlook inbox rules for a Microsoft account.",
    input: z.object({ account }),
    handler: async (ctx) => ({ account: ctx.alias, ...((await ctx.gmail.listFilters()) as object) }),
  }),
  tool({
    name: "create_filter",
    outlook: outlook.createFilter,
    title: "Create filter",
    group: "settings",
    scope: SCOPES.settings,
    description: "Create a Gmail filter, or an Outlook inbox rule for a Microsoft account. Matching mail can be labelled, archived or marked read.",
    input: z.object({
      account,
      from: z.string().optional(),
      to: z.string().optional(),
      subject: z.string().optional(),
      query: z.string().optional(),
      add_label: z.string().optional().describe("Label name or id to apply"),
      archive: z.boolean().default(false),
      mark_read: z.boolean().default(false),
    }),
    handler: async (ctx, a) => {
      const criteria = Object.fromEntries(Object.entries({ from: a.from, to: a.to, subject: a.subject, query: a.query }).filter(([, v]) => v));
      if (!Object.keys(criteria).length) throw new ToolError("Give at least one of from, to, subject, query.");
      const addLabelIds = a.add_label ? await resolveLabelIds(ctx.gmail, [a.add_label]) : [];
      // Gmail filters act by labels: archive removes INBOX and mark_read removes UNREAD.
      const removeLabelIds = [...(a.archive ? ["INBOX"] : []), ...(a.mark_read ? ["UNREAD"] : [])];
      const f = (await ctx.gmail.createFilter({ criteria, action: { addLabelIds, removeLabelIds } })) as { id: string };
      return { account: ctx.alias, filter_id: f.id };
    },
  }),
  tool({
    name: "list_send_as",
    title: "List send-as addresses",
    group: "settings",
    scope: SCOPES.settings,
    readOnly: true,
    zohoScope: ZOHO_SCOPES.accounts,
    zoho: zoho.listSendAs,
    description: "List configured send-as addresses in Gmail or Zoho Mail. This does not send a message.",
    input: z.object({ account }),
    handler: async (ctx) => ({ account: ctx.alias, ...((await ctx.gmail.listSendAs()) as object) }),
  }),

  // Accounts: needs no mailbox. It only gives the link where the owner adds an account.
  tool({
    name: "add_account",
    title: "Add account link",
    group: "accounts",
    scope: null,
    noAccount: true,
    description: "Return the account management link; accounts cannot be added from chat.",
    input: z.object({}),
    handler: async (ctx) => ({ url: `${ctx.baseUrl}/?add`, note: "Open this link. If it asks you to sign in, sign in, then choose Add an account. Pick Google, Microsoft or Zoho and follow the steps." }),
  }),
];
