import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";

export const ZOHO_CHAT_SCOPES = { chats: "ZohoCliq.Chats.READ", messages: "ZohoCliq.Messages.READ", send: "ZohoCliq.Webhooks.CREATE" } as const;
type Args = { account: string; space_id?: string; kind?: "chat" | "channel"; message_id?: string; thread_id?: string; text?: string; max_results?: number };
type Op = "spaces" | "space" | "messages" | "message" | "send" | "reply";
type Row = Record<string, unknown>;

function chatId(id: unknown): string {
  if (typeof id !== "string" || !/^[A-Za-z0-9:_-]{1,500}$/.test(id)) throw new ToolError("Invalid Zoho Cliq chat id");
  return id;
}
function spaceId(id: unknown): string {
  if (typeof id !== "string" || !id.startsWith("cliq:")) throw new ToolError("Invalid Zoho Cliq space id");
  return chatId(id.slice(5));
}
function messageId(id: unknown): string {
  if (typeof id !== "string" || !/^[A-Za-z0-9_~%$ -]{1,500}$/.test(id) || !id.trim()) throw new ToolError("Invalid Zoho Cliq message id");
  return id;
}
function list(body: Row, key: string): Row[] {
  const value = body[key];
  if (!Array.isArray(value) || value.length > 1000 || value.some((item) => !item || typeof item !== "object" || Array.isArray(item))) throw new ToolError("Zoho Cliq returned an invalid response");
  return value as Row[];
}
const title = (ctx: ToolCtx, v: unknown) => typeof v === "string" ? untrusted(ctx.alias, "chat_metadata", v.slice(0, 2000)) : undefined;
const space = (ctx: ToolCtx, row: Row) => ({ account: ctx.alias, space_id: `cliq:${chatId(row.chat_id)}`, kind: row.chat_type === "channel" ? "channel" : "chat", title: title(ctx, row.name), threaded: false });
function message(ctx: ToolCtx, destination: string, row: Row) {
  const id = messageId(row.id);
  const sender = row.sender && typeof row.sender === "object" && !Array.isArray(row.sender) ? row.sender as Row : {};
  const content = row.content && typeof row.content === "object" && !Array.isArray(row.content) ? row.content as Row : {};
  const text = typeof row.content === "string" ? row.content : typeof content.text === "string" ? content.text : undefined;
  const thread = row.thread_information && typeof row.thread_information === "object" && !Array.isArray(row.thread_information) ? row.thread_information as Row : {};
  const threadId = thread.chat_id === undefined ? undefined : chatId(thread.chat_id);
  const time = typeof row.time === "number" && Number.isFinite(row.time) && row.time >= 0 && row.time <= 8640000000000000 ? new Date(row.time).toISOString() : undefined;
  return { message_id: id, space_id: destination, ...(threadId ? { thread_id: threadId } : {}), sender: title(ctx, sender.name ?? sender.senderName), created: time,
    ...(text !== undefined ? { text: untrusted(ctx.alias, id, text.slice(0, 10000)), ...(text.length > 10000 ? { truncated: true, note: "Message text was shortened." } : {}) } : { note: "This message has non-text content." }) };
}

export async function zohoChat(ctx: ToolCtx, args: Args, op: Op) {
  if (!ctx.zoho) throw new ToolError("Zoho Cliq is not available for this account");
  const request = (method: string, path: string, opts?: { query?: Record<string, string | number>; body?: unknown; once?: boolean }) => ctx.zoho!.request<Row>("cliq", method, path, opts);
  if (op === "spaces" || op === "space") {
    const id = op === "space" ? spaceId(args.space_id) : undefined;
    const max = args.max_results ?? 50;
    // Without `joined` Zoho leaves channels out, and a `type` list containing `guests` hides every other chat, so kind is filtered here.
    const result = await request("GET", "/chats", { query: id ? { chat_ids: id } : { joined: "true", limit: 100, ...(args.kind === "channel" ? { type: "channel" } : {}) } });
    // An account with nothing joined may answer `{"list":[]}` instead of `{"chats":[]}`.
    const chats = !id && result.chats === undefined && Array.isArray(result.list) && result.list.length === 0 ? [] : list(result, "chats");
    if (id) {
      if (chats.length !== 1 || chats[0].chat_id !== id) throw new ToolError("Zoho Cliq did not return the requested chat");
      return space(ctx, chats[0]);
    }
    const wanted = chats.filter((item) => (item.chat_type === "channel") === (args.kind === "channel"));
    return { account: ctx.alias, items: wanted.slice(0, max).map((item) => space(ctx, item)), ...(wanted.length >= max || chats.length >= 100 ? { truncated: true, note: "More results may have been omitted." } : {}) };
  }
  const id = spaceId(args.space_id), path = `/chats/${encodeURIComponent(id)}`;
  if (op === "messages" || op === "message") {
    if (args.thread_id) throw new ToolError("Zoho Cliq thread filtering is not available through this tool");
    if (op === "message") {
      const mid = messageId(args.message_id);
      const result = await request("GET", `${path}/messages/${encodeURIComponent(mid)}`);
      if (result.id !== mid) throw new ToolError("Zoho Cliq returned a different message");
      return { account: ctx.alias, ...message(ctx, args.space_id!, result) };
    }
    const max = args.max_results ?? 50;
    const result = await request("GET", `${path}/messages`, { query: { limit: max } });
    const items = list(result, "data");
    return { account: ctx.alias, items: items.slice(0, max).map((item) => message(ctx, args.space_id!, item)), ...(items.length >= max ? { truncated: true, note: "More results may have been omitted." } : {}) };
  }
  if (!args.text || args.text.length > 5000) throw new ToolError("Zoho Cliq messages must contain 1 to 5000 characters");
  const chats = list(await request("GET", "/chats", { query: { chat_ids: id } }), "chats");
  if (chats.length !== 1 || chats[0].chat_id !== id) throw new ToolError("Zoho Cliq did not return the requested chat");
  let destination = path;
  if (op === "reply") {
    const thread = chatId(args.thread_id);
    const main = await request("GET", `/threads/${encodeURIComponent(thread)}/messages/main`);
    const info = main.thread_information && typeof main.thread_information === "object" && !Array.isArray(main.thread_information) ? main.thread_information as Row : {};
    if (info.chat_id !== thread) throw new ToolError("Zoho Cliq did not confirm the thread identity");
    const rootId = messageId(main.id);
    const root = await request("GET", `${path}/messages/${encodeURIComponent(rootId)}`);
    const rootInfo = root.thread_information && typeof root.thread_information === "object" && !Array.isArray(root.thread_information) ? root.thread_information as Row : {};
    if (root.id !== rootId || rootInfo.chat_id !== thread) throw new ToolError("Zoho Cliq could not confirm that the thread belongs to this chat");
    destination = `/chats/${encodeURIComponent(thread)}`;
  }
  const sent = await request("POST", `${destination}/message`, { body: { text: args.text, sync_message: true }, once: true });
  if (typeof sent.message_id !== "string" || !sent.message_id.trim()) throw new ToolError("Zoho Cliq send outcome is uncertain; check the destination before retrying");
  return { account: ctx.alias, destination: args.space_id, message_id: sent.message_id };
}
