import { words } from "../lib.mjs";

export const area = "chat";
export const tools = ["list_chat_spaces", "send_chat_message", "list_chat_messages"];

const providerOf = (space) => (space.startsWith("spaces/") ? "google" : space.startsWith("cliq:") ? "zoho" : /^(?:chat|channel):/.test(space) ? "microsoft" : null);

export async function run(t) {
  await t.step("list_chat_spaces", { max_results: 10 }, { check: (d) => Array.isArray(d.items) });
  if (!t.can("send_chat_message")) return;
  const space = t.cfg.chatSpace;
  // A chat message cannot be deleted by a tool, so one account posts one message, and only to the space set aside for it.
  const sender = t.peers.find((p) => p.provider === providerOf(space));
  if (!space || sender !== t) return t.note("send_chat_message", "skipped", space ? "chat_space_elsewhere" : "chat_space_not_set");
  if (!t.cfg.allowSend) return t.note("send_chat_message", "skipped", "send_not_allowed");
  const unproven = await t.proveChatSpace();
  if (unproven) return t.note("send_chat_message", "skipped", unproven);
  const text = `${t.prefix} chat message`;
  if (await t.step("send_chat_message", { space_id: space, text }, { check: (d) => !!d.message_id })) {
    await t.step("list_chat_messages", { space_id: space, max_results: 50 }, { tries: 4, check: (d) => d.items.some((m) => words(m.text) === text) });
  }
}
