import { words } from "../lib.mjs";

export const area = "chat";
export const tools = ["list_chat_spaces", "get_chat_space", "send_chat_message", "list_chat_messages", "get_chat_message"];

const providerOf = (space) => (space.startsWith("spaces/") ? "google" : space.startsWith("cliq:") ? "zoho" : /^(?:chat|channel):/.test(space) ? "microsoft" : null);

/** Posts the run's one chat message. Returns its text, or null. */
async function send(t) {
  if (!t.can("send_chat_message")) return null;
  const space = t.cfg.chatSpace;
  const skip = (cls) => { t.note("send_chat_message", "skipped", cls); return null; };
  // A chat message cannot be deleted by a tool, so one account posts one message, and only to the space set aside for it.
  const sender = t.peers.find((p) => p.provider === providerOf(space));
  if (!space || sender !== t) return skip(space ? "chat_space_elsewhere" : "chat_space_not_set");
  if (!t.cfg.allowSend) return skip("send_not_allowed");
  const unproven = await t.proveChatSpace();
  if (unproven) return skip(unproven);
  const text = `${t.prefix} chat message`;
  return (await t.step("send_chat_message", { space_id: space, text }, { check: (d) => !!d.message_id })) ? text : null;
}

const listed = (t, space_id, options) => t.step("list_chat_messages", { space_id, max_results: 50 }, options);

/** Reads one space: the test space where this account has it, else the first one listed. */
async function read(t, spaces) {
  const own = providerOf(t.cfg.chatSpace) === t.provider ? spaces?.items.find((s) => s.space_id === t.cfg.chatSpace)?.space_id : undefined;
  const space_id = own ?? spaces?.items[0]?.space_id;
  if (!space_id) {
    for (const tool of ["get_chat_space", "list_chat_messages", "get_chat_message"]) if (spaces && t.can(tool)) t.note(tool, "skipped", "no_chat_space");
    return null;
  }
  await t.step("get_chat_space", { space_id }, { check: (d) => d.space_id === space_id });
  const page = await listed(t, space_id, { check: (d) => Array.isArray(d.items) });
  return page && { space_id, message: page.items[0] };
}

export async function run(t) {
  const spaces = await t.step("list_chat_spaces", { max_results: 10 }, { check: (d) => Array.isArray(d.items) });
  // Reading comes first, so that the reason a message was not posted is the last word on the case.
  let seen = await read(t, spaces);
  const text = await send(t);
  if (text) {
    const space_id = t.cfg.chatSpace, holds = (m) => words(m.text) === text;
    const page = await listed(t, space_id, { tries: 4, check: (d) => d.items.some(holds), step: "after_send" });
    if (page) seen = { space_id, message: page.items.find(holds) };
  }
  if (!seen) return;
  const { space_id, message } = seen;
  if (!message) return t.can("get_chat_message") ? t.note("get_chat_message", "skipped", "no_chat_message") : undefined;
  await t.step("get_chat_message", { space_id, message_id: message.message_id }, { tries: 3, check: (d) => d.message_id === message.message_id });
}
