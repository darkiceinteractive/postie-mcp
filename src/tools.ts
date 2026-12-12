// The tool catalogue. Every tool is one row in TOOLS: its Gmail handler here, its Microsoft Graph version as the row's `outlook` handler (outlook-tools.ts),
// and its Zoho Mail version as the row's `zoho` handler (zoho-tools.ts).
// Whether a tool may run is decided in hub.ts from the row's group and scope and the per-account switches, never here and never by the client.
// providers.ts says which handler and scope of a row each provider uses. A row with no `outlook` or `zoho` handler is refused for that provider's accounts. Message bodies and attachment text go through untrusted(); subjects, senders and snippets do not.

import { z } from "zod";
import { fromB64, toB64 } from "./crypto";
import type { GmailClient } from "./gmail";
import type { GraphClient } from "./graph";
import { MS_SCOPES } from "./microsoft";
import * as outlook from "./outlook-tools";
import { buildMessage, toRaw } from "./mime";
import { MAX_ATTACHMENT_BYTES, ToolError, bareAddress, splitAddresses, untrusted } from "./tool-common";
import { ZOHO_SCOPES } from "./zoho";
import type { ZohoClient } from "./zoho-client";
import * as zoho from "./zoho-tools";

/** Gmail OAuth scopes. Each tool row names the one it needs. */
export const SCOPES = {
  read: "https://www.googleapis.com/auth/gmail.readonly",
  modify: "https://www.googleapis.com/auth/gmail.modify",
  compose: "https://www.googleapis.com/auth/gmail.compose",
  settings: "https://www.googleapis.com/auth/gmail.settings.basic",
} as const;

/** Scopes requested on every Google link. SCOPES.settings is added only when the owner asks for it. */
export const BASE_SCOPES: string[] = [SCOPES.read, SCOPES.modify, SCOPES.compose];

/** The tool groups. The owner switches them on or off per account. GROUPS gives the starting state. */
export type Group = "read" | "organise" | "draft" | "send" | "settings" | "accounts";

/** `label` is shown on the account page. `defaultOn` is the starting switch: Send and Settings start off. */
export const GROUPS: Record<Group, { label: string; defaultOn: boolean }> = {
  read: { label: "Read", defaultOn: true },
  organise: { label: "Organise", defaultOn: true },
  draft: { label: "Draft", defaultOn: true },
  send: { label: "Send", defaultOn: false },
  settings: { label: "Settings", defaultOn: false },
  accounts: { label: "Accounts", defaultOn: true },
};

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
 * What a handler receives for one account. For a Microsoft or Zoho account `gmail` is a stand-in that throws, and `graph`
 * or `zoho` is set; for a Google account both are unset.
 */
export interface ToolCtx {
  gmail: GmailClient;
  // Set for Microsoft accounts only.
  graph?: GraphClient;
  // Set for Zoho accounts only.
  zoho?: ZohoClient;
  provider: Provider;
  alias: string;
  email: string;
  accounts: AccountSummary[];
  baseUrl: string;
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
  // Graph permission the tool needs, when it differs from the one mapped from `scope` (see PROVIDERS.microsoft.scopeFor in providers.ts).
  msScope?: string;
  // Zoho Mail version of the tool. A tool without one is refused for Zoho accounts.
  zoho?: (ctx: ToolCtx, args: any) => Promise<unknown>;
  // Zoho scope the tool needs, when it differs from the one mapped from `scope` (see PROVIDERS.zoho.scopeFor).
  zohoScope?: string;
  noAccount?: boolean;
  allowAll?: boolean;
  // Fan-out lowers `max_results` per account to fit the subrequest budget.
  budgeted?: boolean;
  readOnly?: boolean;
  destructive?: boolean;
}

// Typed wrapper types: tool() infers the arguments from `input`, so handlers are checked, then widens the row to ToolDef.
type Def<S extends z.ZodObject<z.ZodRawShape>> = Omit<ToolDef, "handler" | "input" | "outlook" | "zoho"> & {
  input: S;
  handler: (ctx: ToolCtx, args: z.infer<S>) => Promise<unknown>;
  outlook?: (ctx: ToolCtx, args: z.infer<S>) => Promise<unknown>;
  zoho?: (ctx: ToolCtx, args: z.infer<S>) => Promise<unknown>;
};
const tool = <S extends z.ZodObject<z.ZodRawShape>>(def: Def<S>): ToolDef => def as unknown as ToolDef;

const account = z.string().min(1).describe('Account alias or email address; "default" picks the default account');
// Ids go into the request path, encoded. Dots are refused so "." and ".." cannot change which endpoint is called.
// Outlook ids are base64 that keeps "=" padding and may hold "+" and "/"; every id is percent-encoded as one path segment.
// Quotes are refused because a conversation id goes into an OData filter.
const mailId = (what: string, max = 512) => z.string().regex(new RegExp(`^[A-Za-z0-9_=+/-]{1,${max}}$`), `Not a valid ${what}`).describe(what);
const threadId = mailId("Thread id (a Gmail thread id or an Outlook conversation id)");
const messageId = mailId("Message id");
const draftId = mailId("Draft id");
const htmlBody = z.string().min(1).optional().describe("Optional HTML version of the body, for tables, headings or links. Gmail drafts keep body as the plain-text part. Outlook drafts keep only the HTML and ignore body, which is still required.");
// Some clients send an array argument as a string: a JSON array or a comma-separated list.
// Anything that still does not parse falls through to the array check and is rejected there.
function listFromString(v: unknown): unknown {
  if (typeof v !== "string") return v;
  const s = v.trim();
  if (s.startsWith("[")) {
    try {
      const parsed = JSON.parse(s);
      if (Array.isArray(parsed)) return parsed;
    } catch {
      // Not JSON, for example "[Team] <team@example.test>": treat it as a comma-separated list.
    }
  }
  return splitAddresses(s);
}
const stringList = <T extends z.ZodType>(inner: T) => z.preprocess(listFromString, inner);
const addresses = (min = 0) => stringList(z.array(z.string().min(1)).min(min).max(50));
const labelList = () => stringList(z.array(z.string()).default([]));

type Header = { name: string; value: string };
type Part = { mimeType?: string; filename?: string; body?: { data?: string; size?: number; attachmentId?: string }; parts?: Part[]; headers?: Header[] };
type Msg = { id: string; threadId: string; labelIds?: string[]; snippet?: string; payload?: Part };

const header = (m: Msg, name: string) => m.payload?.headers?.find((h) => h.name.toLowerCase() === name.toLowerCase())?.value ?? "";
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

export const TOOLS: ToolDef[] = [
  // Read: list_accounts needs no account and no scope. The others fetch mail and never change it.
  tool({
    name: "list_accounts",
    title: "List accounts",
    group: "read",
    scope: null,
    noAccount: true,
    readOnly: true,
    description: "List the linked Gmail, Microsoft and Zoho accounts with alias, address, provider, default flag and status, and the link to the page where accounts are managed. Use the alias as `account` in other tools.",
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
    description: 'Search threads with Gmail query syntax. `account` may be "all" to search every enabled account (up to 10), Gmail, Microsoft and Zoho alike. For Microsoft accounts is:, in:, label:, newer_than:, older_than:, after: and before: are applied as filters and the rest goes to Outlook search.',
    input: z.object({
      account,
      query: z.string().describe("Search query, for example: from:alice is:unread newer_than:7d"),
      max_results: z.number().int().min(1).max(25).default(10),
      include_spam_trash: z.boolean().default(false).describe("Also search Spam and Trash, which are left out by default"),
    }),
    handler: async (ctx, a) => {
      // One list call, then one metadata call per thread. That cost is why the tool is `budgeted`: with account "all" hub.ts lowers max_results.
      const { threads = [], nextPageToken } = await ctx.gmail.searchThreads(a.query, a.max_results, a.include_spam_trash);
      const items = await Promise.all(
        threads.map(async (t) => {
          const full = (await ctx.gmail.getThread(t.id, "metadata")) as { messages?: Msg[] };
          const msgs = full.messages ?? [];
          const first = msgs[0];
          const last = msgs[msgs.length - 1];
          return {
            thread_id: t.id,
            subject: first ? header(first, "Subject") : "",
            from: last ? header(last, "From") : "",
            date: last ? header(last, "Date") : "",
            messages: msgs.length,
            labels: last?.labelIds ?? [],
            snippet: last?.snippet ?? "",
          };
        }),
      );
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
      'Check for mail that arrived, or was sent, since the last check. For clients that are not sent new-mail events: call it when asked, or on a schedule. The first call returns no mail, only a `cursor` that marks now. Pass the cursor back on the next call to get what came since, oldest first, each message once, with a new cursor. `account` may be "all" (the default) for every enabled account, Gmail, Microsoft and Zoho alike. Each message has its account, ids, date and From, To and Subject, never the body: read it with get_thread. From, To and Subject are third-party text inside UNTRUSTED_EMAIL_CONTENT blocks. When `has_more` is true, call again with the new cursor.',
    input: z.object({
      account: z.string().min(1).default("all").describe('Account alias or email address, or "all" (the default) for every enabled account'),
      cursor: z.string().max(1_000_000).optional().describe("The cursor from the last call. Leave it out on the first call."),
      kind: z.enum(["received", "sent"]).default("received").describe("received: new mail in the inbox. sent: mail sent from the account. Each kind has its own cursor."),
      since_minutes: z.number().int().min(1).max(10_080).optional().describe("Only when there is no cursor to pass, as in a scheduled run that starts fresh: look back this many minutes instead of starting from now. Use a little more than the time between runs; mail near the edge can then show up twice."),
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
    description: `Fetch an attachment (limit ${MAX_ATTACHMENT_BYTES} bytes). Set as_text to read it as UTF-8 text; otherwise base64 is returned.`,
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
    description: "Create a draft. It is not sent; the owner reviews it in Gmail or Outlook.",
    input: z.object({ account, to: addresses(1), cc: addresses().optional(), bcc: addresses().optional(), subject: z.string(), body: z.string(), html_body: htmlBody, from: z.string().optional().describe("Send-as address, if not the account itself") }),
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
    description: "Create a reply draft in an existing thread, keeping In-Reply-To and References. Set reply_all to include other recipients.",
    input: z.object({ account, thread_id: threadId, body: z.string(), html_body: htmlBody, reply_all: z.boolean().default(false) }),
    handler: async (ctx, a) => {
      const t = (await ctx.gmail.getThread(a.thread_id, "metadata")) as { messages?: Msg[] };
      const msgs = (t.messages ?? []).filter((m) => !m.labelIds?.includes("DRAFT"));
      const last = msgs[msgs.length - 1];
      if (!last) throw new ToolError("Thread has no messages to reply to.");
      const self = ctx.email.toLowerCase();
      const fromSelf = bareAddress(header(last, "From")).toLowerCase() === self;
      // Reply to the sender (Reply-To if set). If the latest message is the owner's own, reply to its recipients instead.
      // Reply-all adds the other To and Cc addresses, minus the owner and the primary recipients.
      const primary = (fromSelf ? splitAddresses(header(last, "To")) : splitAddresses(header(last, "Reply-To") || header(last, "From"))).map(bareAddress);
      const others = a.reply_all ? [...(fromSelf ? [] : splitAddresses(header(last, "To"))), ...splitAddresses(header(last, "Cc"))].map(bareAddress) : [];
      const cc = [...new Set(others)].filter((x) => x.toLowerCase() !== self && !primary.includes(x));
      const messageId = header(last, "Message-ID");
      const refs = [header(last, "References"), messageId].filter(Boolean).join(" ");
      const raw = toRaw(buildMessage({ to: primary, cc, subject: reSubject(header(msgs[0], "Subject")), inReplyTo: messageId || undefined, references: refs || undefined, body: a.body, html: a.html_body }));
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
    description: "Create a draft forwarding a message inline. Attachments are not carried over.",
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
      const d = (await ctx.gmail.createDraft(toRaw(buildMessage({ to: a.to, subject: fwdSubject(header(m, "Subject")), body: text })))) as { id: string; message?: { threadId: string } };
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
    description: "Replace a draft's body, and optionally its recipients or subject. Omitted fields keep their current value; reply headers are preserved.",
    input: z.object({ account, draft_id: draftId, body: z.string(), html_body: htmlBody, to: addresses().optional(), cc: addresses().optional(), bcc: addresses().optional(), subject: z.string().optional() }),
    handler: async (ctx, a) => {
      // Gmail has no partial draft update. The draft is rebuilt from its current headers plus the changes, then replaced.
      const cur = (await ctx.gmail.getDraft(a.draft_id, "metadata")) as { message?: Msg };
      const m = cur.message;
      if (!m) throw new ToolError("Draft not found.");
      const list = (name: string) => splitAddresses(header(m, name)).map(bareAddress);
      const raw = toRaw(buildMessage({
        to: a.to ?? list("To"),
        cc: a.cc ?? list("Cc"),
        bcc: a.bcc ?? list("Bcc"),
        subject: a.subject ?? header(m, "Subject"),
        inReplyTo: header(m, "In-Reply-To") || undefined,
        references: header(m, "References") || undefined,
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
    description: "List send-as addresses. Gmail only.",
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
    description: "Return the link where the owner adds another Google, Microsoft or Zoho account. Accounts cannot be added from chat.",
    input: z.object({}),
    handler: async (ctx) => ({ url: `${ctx.baseUrl}/`, note: "Open this link, sign in, and choose Add a Google account, Add a Microsoft account or Add a Zoho account." }),
  }),
];

export const TOOL_BY_NAME = new Map(TOOLS.map((t) => [t.name, t]));
