import { z } from "zod";
import type { Area } from "./areas";
import type { Provider, ToolCtx, ToolDef } from "./mail-tools";
import { ToolError, untrusted } from "./tool-common";
import { graphChatRequest } from "./outlook-chat";
import { zohoChat, ZOHO_CHAT_SCOPES } from "./zoho-chat";
import { availableInRegion } from "./zoho-client";

export const CHAT_SCOPES = {
  spaces: "https://www.googleapis.com/auth/chat.spaces.readonly",
  messages: "https://www.googleapis.com/auth/chat.messages.readonly",
  send: "https://www.googleapis.com/auth/chat.messages.create",
} as const;
export const MS_CHAT_SCOPES = {
  chat: "Chat.Read", teams: "Team.ReadBasic.All", channels: "Channel.ReadBasic.All",
  messages: "ChannelMessage.Read.All", send: "ChatMessage.Send", channelSend: "ChannelMessage.Send",
} as const;

const account = z.string().min(1).max(320).refine((v) => v.toLowerCase() !== "all", "Use one account");
const writeAccount = account.refine((v) => v.toLowerCase() !== "default", "Name the sending account");
const id = z.string().min(1).max(1500).regex(/^[A-Za-z0-9_+\/=:@%.~$ -]+$/).refine((v) => !/(^|\/)\.{1,2}(\/|$)/.test(v), "Invalid id");
const kind = z.enum(["chat", "channel"]).default("chat");
const spaceArgs = { account, space_id: id };
const listSpaces = z.object({ account, kind, max_results: z.number().int().min(1).max(100).default(50) });
const getSpace = z.object(spaceArgs);
const listMessages = z.object({ ...spaceArgs, thread_id: id.optional(), max_results: z.number().int().min(1).max(100).default(50) });
const getMessage = z.object({ ...spaceArgs, message_id: id, thread_id: id.optional() });
const send = z.object({ ...spaceArgs, account: writeAccount, text: z.string().min(1).max(10000) });
const reply = z.object({ ...spaceArgs, account: writeAccount, thread_id: id, text: z.string().min(1).max(10000) });

type Args = { account: string; space_id?: string; kind?: "chat" | "channel"; message_id?: string; thread_id?: string; text?: string; max_results?: number };
type Op = "spaces" | "space" | "messages" | "message" | "send" | "reply";
export class ChatBudget {
  used = 0;
  take() {
    if (this.used >= 8) throw new ToolError("Chat request budget exceeded");
    this.used++;
  }
}
const providerCall = (budget: ChatBudget) => { budget.take(); budget.take(); };
const enc = encodeURIComponent;
const segment = (s: string) => { if (!s || s === "." || s === "..") throw new ToolError("Invalid destination"); return enc(s); };
const googleSpace = (id: string) => { const m = /^spaces\/([A-Za-z0-9_-]+)$/.exec(id); if (!m) throw new ToolError("Invalid Google Chat space id"); return `spaces/${segment(m[1])}`; };
const googleChild = (space: string, child: string, collection: string) => {
  const prefix = `${space}/${collection}/`;
  if (!child.startsWith(prefix) || !/^[A-Za-z0-9_.-]+$/.test(child.slice(prefix.length))) throw new ToolError(`Invalid ${collection} id`);
  return `${googleSpace(space)}/${collection}/${segment(child.slice(prefix.length))}`;
};
const msSpace = (id: string) => {
  const parts = id.split(":");
  try {
    if (parts[0] === "chat" && parts.length === 2) return { kind: "chat" as const, path: `/chats/${segment(decodeURIComponent(parts[1]))}` };
    if (parts[0] === "channel" && parts.length === 3) return { kind: "channel" as const, path: `/teams/${segment(decodeURIComponent(parts[1]))}/channels/${segment(decodeURIComponent(parts[2]))}` };
  } catch { throw new ToolError("Invalid Teams space id"); }
  throw new ToolError("Invalid Teams space id");
};
const msId = (kind: string, ...parts: string[]) => `${kind}:${parts.map(enc).join(":")}`;
const compact = (v: Record<string, unknown>) => Object.fromEntries(Object.entries(v).filter(([, value]) => value !== undefined && value !== null));
const limited = (items: unknown[], more: boolean) => ({ items, ...(more ? { truncated: true, note: "More results were omitted to stay within request limits." } : {}) });
const label = (alias: string, value: unknown) => typeof value === "string" ? untrusted(alias, "chat_metadata", value.slice(0, 2000)) : undefined;
const message = (alias: string, space: string, m: any, provider: Provider) => {
  const google = provider === "google";
  const text = google ? m.text : m.body?.content;
  return compact({ message_id: google ? m.name : m.id, space_id: space, thread_id: google ? m.thread?.name : m.replyToId, parent_id: google ? undefined : m.replyToId,
    sender: label(alias, google ? m.sender?.displayName : m.from?.user?.displayName), created: google ? m.createTime : m.createdDateTime,
    edited: google ? m.lastUpdateTime : m.lastEditedDateTime, text: typeof text === "string" ? untrusted(alias, String(google ? m.name : m.id).replace(/[^A-Za-z0-9_.-]/g, "_"), text.slice(0, 10000)) : undefined,
    ...(typeof text === "string" && text.length > 10000 ? { truncated: true, note: "Message text was shortened." } : {}) });
};

function required(provider: Provider, op: Op, a: Args): string[] {
  if (provider === "google") return op === "spaces" || op === "space" ? [CHAT_SCOPES.spaces] : op === "send" || op === "reply" ? [CHAT_SCOPES.spaces, CHAT_SCOPES.send] : [CHAT_SCOPES.messages];
  if (provider === "zoho") return op === "spaces" || op === "space" ? [ZOHO_CHAT_SCOPES.chats] : op === "send" ? [ZOHO_CHAT_SCOPES.chats, ZOHO_CHAT_SCOPES.send] : op === "reply" ? [ZOHO_CHAT_SCOPES.chats, ZOHO_CHAT_SCOPES.messages, ZOHO_CHAT_SCOPES.send] : [ZOHO_CHAT_SCOPES.messages];
  const channel = op === "spaces" ? a.kind === "channel" : a.space_id?.startsWith("channel:");
  if (op === "spaces") return channel ? [MS_CHAT_SCOPES.teams, MS_CHAT_SCOPES.channels] : [MS_CHAT_SCOPES.chat];
  if (op === "space") return channel ? [MS_CHAT_SCOPES.channels] : [MS_CHAT_SCOPES.chat];
  if (op === "reply") return [MS_CHAT_SCOPES.channels, MS_CHAT_SCOPES.channelSend, MS_CHAT_SCOPES.messages];
  if (op === "send") return channel ? [MS_CHAT_SCOPES.channels, MS_CHAT_SCOPES.channelSend] : [MS_CHAT_SCOPES.chat, MS_CHAT_SCOPES.send];
  return [channel ? MS_CHAT_SCOPES.messages : MS_CHAT_SCOPES.chat];
}

async function google(ctx: ToolCtx, a: Args, op: Op) {
  const budget = new ChatBudget();
  const request: NonNullable<ToolCtx["chatRequest"]> = (method, path, opts) => { providerCall(budget); return ctx.chatRequest!(method, path, opts); };
  const space = a.space_id;
  if (op === "spaces") {
    const r = await request("GET", "spaces", { query: { pageSize: a.max_results } });
    return { account: ctx.alias, ...limited((r.spaces ?? []).slice(0, a.max_results).map((s: any) => compact({ account: ctx.alias, space_id: s.name, kind: s.spaceType, title: label(ctx.alias, s.displayName), threaded: s.spaceThreadingState === "THREADED_MESSAGES", web_link: s.spaceUri })), !!r.nextPageToken || (r.spaces ?? []).length > a.max_results!) };
  }
  const path = googleSpace(space!);
  if (op === "space") {
    const s = await request("GET", path);
    return compact({ account: ctx.alias, space_id: s.name, kind: s.spaceType, title: label(ctx.alias, s.displayName), threaded: s.spaceThreadingState === "THREADED_MESSAGES", web_link: s.spaceUri });
  }
  if (op === "messages") {
    if (a.thread_id) googleChild(space!, a.thread_id, "threads");
    const r = await request("GET", `${path}/messages`, { query: { pageSize: a.max_results, orderBy: "createTime desc", ...(a.thread_id ? { filter: `thread.name = ${a.thread_id}` } : {}) } });
    return { account: ctx.alias, ...limited((r.messages ?? []).slice(0, a.max_results).filter((m: any) => !m.deleteTime).map((m: any) => message(ctx.alias, space!, m, "google")), !!r.nextPageToken || (r.messages ?? []).length > a.max_results!) };
  }
  if (op === "message") {
    const m = await request("GET", googleChild(space!, a.message_id!, "messages"));
    if (m.deleteTime) throw new ToolError("This message was deleted");
    return { account: ctx.alias, ...message(ctx.alias, space!, m, "google") };
  }
  const info = await request("GET", path);
  if (op === "reply") {
    googleChild(space!, a.thread_id!, "threads");
    if (info.spaceThreadingState !== "THREADED_MESSAGES") throw new ToolError("This space does not support thread replies");
  }
  const result = await request("POST", `${path}/messages`, { ...(op === "reply" ? { query: { messageReplyOption: "REPLY_MESSAGE_OR_FAIL" } } : {}), body: { text: a.text, ...(op === "reply" ? { thread: { name: a.thread_id } } : {}) } });
  if (typeof result?.name !== "string" || !result.name.trim()) throw new ToolError("Google Chat send outcome is uncertain; check the destination before retrying");
  return compact({ account: ctx.alias, destination: space, message_id: result.name, created: result.createTime });
}

async function microsoft(ctx: ToolCtx, a: Args, op: Op) {
  const budget = new ChatBudget();
  const request = async (method: string, path: string, opts?: { query?: Record<string, string | number | undefined>; body?: unknown }) => {
    providerCall(budget);
    return graphChatRequest(ctx, method, path, opts);
  };
  if (op === "spaces") {
    if (a.kind !== "channel") {
      const r = await request("GET", "/me/chats", { query: { $top: Math.min(a.max_results!, 50) } });
      return { account: ctx.alias, ...limited((r.value ?? []).slice(0, a.max_results).map((s: any) => compact({ account: ctx.alias, space_id: msId("chat", s.id), kind: "chat", title: label(ctx.alias, s.topic), threaded: false, web_link: s.webUrl })), !!r["@odata.nextLink"] || (r.value ?? []).length > a.max_results!) };
    }
    const teams = await request("GET", "/me/joinedTeams");
    const out: unknown[] = [];
    let more = !!teams["@odata.nextLink"];
    for (const team of teams.value ?? []) {
      if (budget.used > 6 || out.length >= a.max_results!) { more = true; break; }
      const channels = await request("GET", `/teams/${segment(team.id)}/channels`);
      for (const s of channels.value ?? []) {
        if (out.length >= a.max_results!) { more = true; break; }
        out.push(compact({ account: ctx.alias, space_id: msId("channel", team.id, s.id), kind: "channel", title: label(ctx.alias, s.displayName), threaded: true, web_link: s.webUrl }));
      }
      if (channels["@odata.nextLink"]) more = true;
    }
    return { account: ctx.alias, ...limited(out, more) };
  }
  const space = msSpace(a.space_id!);
  if (op === "space") {
    const s = await request("GET", space.path);
    return compact({ account: ctx.alias, space_id: a.space_id, kind: space.kind, title: label(ctx.alias, s.displayName ?? s.topic), threaded: space.kind === "channel", web_link: s.webUrl });
  }
  const messages = `${space.path}/messages`;
  if (op === "messages") {
    if (a.thread_id && space.kind !== "channel") throw new ToolError("Thread replies are not available for Teams chats");
    const path = a.thread_id ? `${messages}/${segment(a.thread_id)}/replies` : messages;
    const r = await request("GET", path, { query: { $top: Math.min(a.max_results!, 50) } });
    return { account: ctx.alias, ...limited((r.value ?? []).slice(0, a.max_results).filter((m: any) => !m.deletedDateTime).map((m: any) => message(ctx.alias, a.space_id!, m, "microsoft")), !!r["@odata.nextLink"] || (r.value ?? []).length > a.max_results!) };
  }
  if (op === "message") {
    if (a.thread_id && space.kind !== "channel") throw new ToolError("Thread replies are not available for Teams chats");
    const path = a.thread_id ? `${messages}/${segment(a.thread_id)}/replies/${segment(a.message_id!)}` : `${messages}/${segment(a.message_id!)}`;
    const m = await request("GET", path);
    if (m.deletedDateTime) throw new ToolError("This message was deleted");
    return { account: ctx.alias, ...message(ctx.alias, a.space_id!, m, "microsoft") };
  }
  if (op === "reply" && space.kind !== "channel") throw new ToolError("Thread replies are not available for Teams chats");
  await request("GET", op === "reply" ? `${messages}/${segment(a.thread_id!)}` : space.path);
  const result = await request("POST", op === "reply" ? `${messages}/${segment(a.thread_id!)}/replies` : messages, { body: { body: { contentType: "text", content: a.text } } });
  if (typeof result?.id !== "string" || !result.id.trim()) throw new ToolError("Microsoft Teams send outcome is uncertain; check the destination before retrying");
  return compact({ account: ctx.alias, destination: a.space_id, message_id: result.id, created: result.createdDateTime });
}

function row(name: string, title: string, input: z.ZodObject<any>, op: Op): ToolDef {
  const write = op === "send" || op === "reply";
  return { name, title, description: `${title}.`, input, group: write ? "chat_send" : "chat", scope: null, chat: true, budgeted: true, readOnly: !write,
    requiredScopes: (provider, args) => required(provider, op, args), handler: (ctx, args) => google(ctx, args, op), outlook: (ctx, args) => microsoft(ctx, args, op), zoho: (ctx, args) => zohoChat(ctx, args, op) };
}
export const CHAT_TOOLS = [
  row("list_chat_spaces", "List chat spaces", listSpaces, "spaces"), row("get_chat_space", "Get a chat space", getSpace, "space"),
  row("list_chat_messages", "List chat messages", listMessages, "messages"), row("get_chat_message", "Get a chat message", getMessage, "message"),
  row("send_chat_message", "Send a chat message", send, "send"), row("reply_chat_message", "Reply in a chat thread", reply, "reply"),
];
export const chat: Area = {
  id: "chat", label: "Chat", description: "Read and send chat messages",
  eligible: (account) => account.provider === "zoho" ? availableInRegion("cliq")(account) : account.chatEligible,
  scopes: { google: [CHAT_SCOPES.spaces, CHAT_SCOPES.messages], microsoft: [MS_CHAT_SCOPES.chat], zoho: [ZOHO_CHAT_SCOPES.chats, ZOHO_CHAT_SCOPES.messages] },
  services: {
    chat_send: { label: "Send chat messages", description: "Permission to send chat messages", scopes: { google: [CHAT_SCOPES.send], microsoft: [MS_CHAT_SCOPES.send], zoho: [ZOHO_CHAT_SCOPES.send] } },
    chat_channels: { label: "Teams channels", description: "Read joined teams and channels", scopes: { google: [], microsoft: [MS_CHAT_SCOPES.teams, MS_CHAT_SCOPES.channels, MS_CHAT_SCOPES.messages], zoho: [] } },
    chat_channel_send: { label: "Send to Teams channels", description: "Permission to post in channels", scopes: { google: [], microsoft: [MS_CHAT_SCOPES.channelSend], zoho: [] } },
  },
  groups: [{ id: "chat", label: "Chat", description: "Read chat spaces and messages", defaultOn: true }, { id: "chat_send", label: "Send chat messages", description: "Post messages and replies", defaultOn: false }],
  tools: CHAT_TOOLS,
};
