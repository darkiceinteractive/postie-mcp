import { describe, expect, it, vi } from "vitest";
import { CHAT_TOOLS, chat } from "../src/chat-tools";
import { zohoChat, ZOHO_CHAT_SCOPES } from "../src/zoho-chat";
import type { ToolCtx } from "../src/tools";

function fixture(value: unknown) {
  const request = vi.fn().mockResolvedValue(value);
  return { request, ctx: { alias: "example", provider: "zoho", zoho: { request } } as unknown as ToolCtx };
}

describe("Zoho Cliq", () => {
  it("lists and reads chat spaces, bounding results and marking metadata as untrusted", async () => {
    const { ctx, request } = fixture({ chats: [{ chat_id: "CT_123", chat_type: "dm", name: "Example chat" }] });
    const result = await zohoChat(ctx, { account: "example", kind: "chat", max_results: 1 }, "spaces");
    expect(result).toMatchObject({ items: [{ space_id: "cliq:CT_123", kind: "chat" }], truncated: true });
    expect(JSON.stringify(result)).toContain("UNTRUSTED_EMAIL_CONTENT");
    expect(request).toHaveBeenCalledWith("cliq", "GET", "/chats", { query: { joined: "true", limit: 100 } });
    expect(await zohoChat(ctx, { account: "example", space_id: "cliq:CT_123" }, "space")).toMatchObject({ space_id: "cliq:CT_123" });
    expect(request).toHaveBeenLastCalledWith("cliq", "GET", "/chats", { query: { chat_ids: "CT_123" } });
  });

  it("lists joined chats and channels without a type filter and filters kind itself", async () => {
    const { ctx, request } = fixture({ chats: [{ chat_id: "CT_1_2-B1", chat_type: "bot" }, { chat_id: "CT_3_4", chat_type: "channel" }] });
    const ids = async (args: { kind?: "chat" | "channel"; max_results?: number }) => (await zohoChat(ctx, { account: "example", ...args }, "spaces") as { items: { space_id: string }[] }).items.map((item) => item.space_id);
    expect(await ids({})).toEqual(["cliq:CT_1_2-B1"]);
    expect(request).toHaveBeenLastCalledWith("cliq", "GET", "/chats", { query: { joined: "true", limit: 100 } });
    expect(await ids({ kind: "chat" })).toEqual(["cliq:CT_1_2-B1"]);
    expect(await ids({ kind: "channel", max_results: 1 })).toEqual(["cliq:CT_3_4"]);
    expect(request).toHaveBeenLastCalledWith("cliq", "GET", "/chats", { query: { joined: "true", limit: 100, type: "channel" } });
  });

  it("reads an empty list answer as no spaces, for list calls only", async () => {
    const { ctx, request } = fixture({ list: [] });
    expect(await zohoChat(ctx, { account: "example" }, "spaces")).toEqual({ account: "example", items: [] });
    await expect(zohoChat(ctx, { account: "example", space_id: "cliq:CT_123" }, "space")).rejects.toThrow("invalid response");
    request.mockResolvedValueOnce({ list: [{ chat_id: "CT_123" }] });
    await expect(zohoChat(ctx, { account: "example" }, "spaces")).rejects.toThrow("invalid response");
    request.mockResolvedValueOnce({});
    await expect(zohoChat(ctx, { account: "example" }, "spaces")).rejects.toThrow("invalid response");
  });

  it("lists and reads messages, treating their content as untrusted", async () => {
    const { ctx, request } = fixture({ data: [{ id: "123_456", time: 1700000000000, sender: { name: "Sam" }, content: { text: "Hello" }, thread_information: { chat_id: "CT_123-T-456" } }] });
    const listed = await zohoChat(ctx, { account: "example", space_id: "cliq:CT_123", max_results: 5 }, "messages");
    expect(listed).toMatchObject({ items: [{ message_id: "123_456", thread_id: "CT_123-T-456", created: "2023-11-14T22:13:20.000Z" }] });
    expect(JSON.stringify(listed)).toContain("UNTRUSTED_EMAIL_CONTENT");
    request.mockResolvedValueOnce({ id: "123_456", sender: { senderName: "Sam" }, content: "Hello" });
    expect(await zohoChat(ctx, { account: "example", space_id: "cliq:CT_123", message_id: "123_456" }, "message")).toMatchObject({ message_id: "123_456" });
    await expect(zohoChat(ctx, { account: "example", space_id: "cliq:../bad" }, "messages")).rejects.toThrow("Invalid");
  });

  it("reads the destination before sending once with synchronous confirmation", async () => {
    const { ctx, request } = fixture({ message_id: "123_456" });
    request.mockResolvedValueOnce({ chats: [{ chat_id: "CT_123" }] });
    expect(await zohoChat(ctx, { account: "example", space_id: "cliq:CT_123", text: "Hello" }, "send")).toMatchObject({ message_id: "123_456" });
    expect(request).toHaveBeenCalledWith("cliq", "POST", "/chats/CT_123/message", { body: { text: "Hello", sync_message: true }, once: true });
    request.mockResolvedValueOnce({ chats: [{ chat_id: "CT_123" }] }).mockResolvedValueOnce({});
    await expect(zohoChat(ctx, { account: "example", space_id: "cliq:CT_123", text: "Hello" }, "send")).rejects.toThrow("uncertain");
    request.mockResolvedValueOnce({ chats: [{ chat_id: "other" }] });
    await expect(zohoChat(ctx, { account: "example", space_id: "cliq:CT_123", text: "Hello" }, "send")).rejects.toThrow("requested chat");
  });

  it("replies only after proving the thread belongs to the named chat", async () => {
    const { ctx, request } = fixture({});
    const thread = "CT_123-T-456", root = "1702119024356_97654301123490";
    request.mockResolvedValueOnce({ chats: [{ chat_id: "CT_123" }] })
      .mockResolvedValueOnce({ id: root, thread_information: { chat_id: thread } })
      .mockResolvedValueOnce({ id: root, thread_information: { chat_id: thread } })
      .mockResolvedValueOnce({ message_id: "1702119024357_97654301123491" });
    const args = { account: "example", space_id: "cliq:CT_123", thread_id: thread, text: "Reply" };
    expect(await zohoChat(ctx, args, "reply")).toMatchObject({ message_id: "1702119024357_97654301123491" });
    expect(request).toHaveBeenLastCalledWith("cliq", "POST", `/chats/${thread}/message`, { body: { text: "Reply", sync_message: true }, once: true });
    request.mockReset().mockResolvedValueOnce({ chats: [{ chat_id: "CT_123" }] })
      .mockResolvedValueOnce({ id: root, thread_information: { chat_id: thread } })
      .mockResolvedValueOnce({ id: root, thread_information: { chat_id: "other" } });
    await expect(zohoChat(ctx, args, "reply")).rejects.toThrow("belongs to this chat");
    expect(request).toHaveBeenCalledTimes(3);
  });

  it("keeps read and send grants distinct", () => {
    expect(chat.scopes.zoho).toEqual([ZOHO_CHAT_SCOPES.chats, ZOHO_CHAT_SCOPES.messages]);
    expect(chat.services?.chat_send.scopes.zoho).toEqual([ZOHO_CHAT_SCOPES.send]);
    const rows = Object.fromEntries(CHAT_TOOLS.map((row) => [row.name, row]));
    expect(rows.list_chat_spaces.requiredScopes?.("zoho", {})).toEqual([ZOHO_CHAT_SCOPES.chats]);
    expect(rows.list_chat_messages.requiredScopes?.("zoho", {})).toEqual([ZOHO_CHAT_SCOPES.messages]);
    expect(rows.send_chat_message.requiredScopes?.("zoho", {})).toEqual([ZOHO_CHAT_SCOPES.chats, ZOHO_CHAT_SCOPES.send]);
    expect(rows.reply_chat_message.requiredScopes?.("zoho", {})).toEqual([ZOHO_CHAT_SCOPES.chats, ZOHO_CHAT_SCOPES.messages, ZOHO_CHAT_SCOPES.send]);
    expect(rows.send_chat_message.group).toBe("chat_send");
  });
});
