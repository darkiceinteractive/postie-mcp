import { outcomeOf } from "../account.mjs";
import { classify, PREFIX, words } from "../lib.mjs";

export const area = "mail";
// Not in `tools`: where archive and star need a delivered message, the account that sends records them for the one that receives,
// which may already have had its turn. So they are only checked for a missing row after every account has had its turn.
export const lateTools = ["archive", "star"];
export const tools = ["list_labels", "check_new_mail", "create_draft", "search", "get_thread", "update_draft", "delete_draft", "send_draft", "mark_read", "modify_labels", "trash", "untrash"];

const TERM = `subject:"${PREFIX.slice(0, -1)}"`;

/** Threads whose subject carries the runner's prefix: drafts, sent and received. */
export async function find(t) {
  if (!t.can("search") || !t.can("trash")) return [];
  const found = new Map();
  for (const query of [`in:drafts ${TERM}`, `in:sent ${TERM}`, TERM]) {
    const page = await t.step("search", { query, max_results: 25, detail: "compact" }, { cleanup: true, quiet: true, step: "find" });
    for (const thread of page?.threads ?? []) {
      found.set(thread.thread_id, { id: thread.thread_id, name: thread.subject, tool: "trash", args: { thread_id: thread.thread_id } });
    }
  }
  return [...found.values()].filter((i) => i.name.startsWith(PREFIX));
}

export const draftUndo = (d) => ({ id: d.draft_id, tool: "delete_draft", args: { draft_id: d.draft_id }, check: (r) => r.deleted === true });
const threadHas = (text) => (d) => d.messages.some((m) => words(m.body).includes(text));
const threadUndo = (id) => ({ id, tool: "trash", args: { thread_id: id }, check: (r) => r.trashed === true });
const flagged = (label) => (d) => d.messages.some((m) => m.labels.includes(label));
const unflagged = (label) => (d) => d.messages.length > 0 && !flagged(label)(d);

/** Changes a thread's flags and reads the thread again to see that the change is there. */
async function mark(t, tool, thread_id, args, check, step) {
  if (await t.step(tool, { thread_id, ...args }, { check: (d) => !!d.thread_id, step })) await t.step("get_thread", { thread_id }, { tries: 3, check, step: `after_${step}` });
}

/** The organise tools on a draft of this run's own, so that no other mail is touched and nothing is sent. */
async function organise(t) {
  if (!t.can("create_draft") || !(t.can("trash") || t.can("delete_draft"))) return;
  // Without delete_draft only trashing the thread removes the draft, so an interrupted run must know that from the start.
  const byDraft = t.can("delete_draft");
  const undo = (d) => (!byDraft && d.thread_id ? threadUndo(d.thread_id) : draftUndo(d));
  const draft = await t.step("create_draft", { to: [t.address], subject: `${t.prefix} organise`, body: "A draft for the organise checks." }, { undo, check: (d) => !!d.thread_id, step: "to_organise" });
  if (!draft) return;
  let thread = draft.thread_id;
  t.own(thread);
  await mark(t, "mark_read", thread, { read: false }, flagged("UNREAD"), "unread");
  await mark(t, "mark_read", thread, { read: true }, unflagged("UNREAD"), "read");
  await mark(t, "modify_labels", thread, { add: ["UNREAD"] }, flagged("UNREAD"), "add");
  await mark(t, "modify_labels", thread, { remove: ["UNREAD"] }, unflagged("UNREAD"), "remove");
  // Outlook refuses to star a draft.
  if (t.provider !== "microsoft") {
    await mark(t, "star", thread, {}, flagged("STARRED"), "star");
    await mark(t, "star", thread, { starred: false }, unflagged("STARRED"), "unstar");
  }
  // A draft that has been trashed is not always a draft again when restored, so from here it is removed by trashing its thread.
  if (!t.can("trash")) return t.undo(draft.draft_id);
  t.replaceUndo(byDraft ? draft.draft_id : thread, threadUndo(thread));
  // Zoho names a single message by its folder, so a move gives the thread a new id.
  const moved = (d) => {
    t.replaceUndo(thread, threadUndo(d.thread_id));
    thread = d.thread_id;
  };
  const trashed = await t.step("trash", { thread_id: thread }, { check: (d) => d.trashed === true });
  if (!trashed) return t.undo(thread);
  moved(trashed);
  await t.step("get_thread", { thread_id: thread }, { tries: 3, check: (d) => d.messages.length > 0 && d.messages.every((m) => m.labels.includes("TRASH")), step: "after_trash" });
  if (!t.can("untrash")) return t.forget(thread);
  const restored = await t.step("untrash", { thread_id: thread }, { check: (d) => d.trashed === false });
  if (!restored) return t.undo(thread);
  moved(restored);
  await t.step("get_thread", { thread_id: thread }, { tries: 3, check: (d) => unflagged("TRASH")(d) &&
    (t.provider !== "microsoft" || (flagged("DRAFT")(d) && unflagged("INBOX")(d))), step: "after_untrash" });
  await t.undo(thread);
}

/** What needs a message that has arrived: the test message this run sent, found by its own subject. */
async function delivered(t, thread_id) {
  t.own(thread_id);
  if (t.provider === "microsoft") await mark(t, "star", thread_id, {}, flagged("STARRED"), "star");
  // Zoho keeps archived mail in its folder, so no read shows that the archive happened.
  if (t.provider === "zoho") {
    if (t.can("archive")) t.note("archive", "skipped", "no_read_check");
  } else await mark(t, "archive", thread_id, {}, unflagged("INBOX"), "archive");
}

/** The first call gives a cursor and the second takes it back. No message content is looked at. */
async function newMail(t) {
  const answered = (d) => typeof d.cursor === "string" && d.cursor.length > 0 && Array.isArray(d.messages);
  const first = await t.step("check_new_mail", {}, { check: answered });
  if (first) await t.step("check_new_mail", { cursor: first.cursor }, { check: answered, step: "with_cursor" });
}

/** A search for this account's own address across its contacts, mail, calendar and files. */
async function person(t) {
  // Discovery tools have no per-account state, so they are asked for only when something they search can be read.
  if (!t.run.tools.has("find_person") || !["search", "search_contacts", "list_events", "search_files"].some((tool) => t.can(tool))) return;
  const { ok, cls, ms } = await t.attempt("find_person", { name: t.prefix, email: t.address }, {
    check: (d) => d.person?.email === t.address && d.coverage.every((c) => c.state !== "failed") &&
      d.coverage.some((c) => c.state === "partial" || c.state.startsWith("searched")),
  });
  // An account found to need relinking earlier in the run is then listed as unavailable, so nothing of it is searched.
  const relink = !ok && t.run.report.results.some((r) => r.account === t.index && r.error_class === "needs_relink");
  const found = relink ? "needs_relink" : cls;
  t.note("find_person", ok ? "pass" : outcomeOf(found), found, ms);
}

async function drafts(t) {
  const subject = `${t.prefix} draft`;
  const draft = await t.step("create_draft", { to: [t.address], subject, body: "First version of the test draft." }, { undo: draftUndo, check: (d) => !!d.draft_id });
  if (!draft) return;
  await t.step("search", { query: `in:drafts subject:"${subject}"`, max_results: 5 }, { tries: 6, check: (d) => d.threads.some((x) => x.subject === subject) });
  await t.step("get_thread", { thread_id: draft.thread_id }, { tries: 3, check: threadHas("First version") });

  let id = draft.draft_id;
  const changed = await t.step("update_draft", { draft_id: id, body: "Second version of the test draft." }, { check: (d) => !!d.draft_id });
  if (changed) {
    t.replaceUndo(id, draftUndo(changed));
    id = changed.draft_id;
    await t.step("get_thread", { thread_id: changed.thread_id ?? draft.thread_id }, { tries: 3, check: threadHas("Second version"), step: "after_update" });
  }
  if (await t.undo(id)) {
    await t.step("search", { query: `in:drafts subject:"${subject}"`, max_results: 5 }, { tries: 6, check: (d) => !d.threads.some((x) => x.subject === subject), step: "gone" });
  }
}

/** Sends one message to the next linked test account, or to itself when there is only one, and finds it there. */
async function send(t) {
  if (!t.can("send_draft")) return;
  if (!t.cfg.allowSend) return t.note("send_draft", "skipped", "send_not_allowed");
  const to = t.peers[(t.peers.indexOf(t) + 1) % t.peers.length];
  if (!t.can("trash") || !to.can("trash") || !to.can("search")) return t.note("send_draft", "skipped", "no_cleanup");
  const subject = `${t.prefix} sent`;
  const mine = (name) => name === subject;
  try {
    const draft = await t.step("create_draft", { to: [to.address], subject, body: "A test message between test accounts." }, { undo: draftUndo, step: "to_send" });
    if (!draft) return;
    const sent = await t.step("send_draft", { draft_id: draft.draft_id }, { check: (d) => d.sent === true });
    // After an unclear answer the draft may be gone or kept. Either way it is found by subject below.
    t.forget(draft.draft_id);
    const found = sent && await to.step("search", { query: `in:inbox subject:"${subject}"`, max_results: 5 }, { tries: 12, check: (d) => d.threads.some((x) => x.subject === subject), step: "received" });
    if (found) await delivered(to, found.threads.find((x) => x.subject === subject).thread_id);
  } finally {
    for (const account of new Set([t, to])) await account.purge(await find(account), mine, "cleanup");
  }
}

/** What goes untried when delete_draft is not ready. With trash, organise() still makes its draft and only the draft checks are lost. */
function noteNoCleanup(t) {
  const lost = ["update_draft"];
  // A message sent to this account is searched for, and that records search.
  if (!t.cfg.allowSend || !t.can("trash")) lost.push("search");
  if (!t.can("trash")) lost.push("create_draft", "get_thread", "mark_read", "modify_labels", "untrash", ...(t.provider === "microsoft" ? [] : ["star"]));
  for (const tool of lost) if (t.can(tool)) t.note(tool, "skipped", "no_cleanup");
}

export async function run(t) {
  await t.step("list_labels", {}, { check: (d) => d.labels.some((l) => /^inbox$/i.test(l.name)) });
  await newMail(t);
  await person(t);
  if (t.can("create_draft")) {
    if (t.can("delete_draft")) await drafts(t);
    else noteNoCleanup(t);
  }
  await organise(t);
  // Without a delivered message there is nothing to check these on.
  const missing = !t.cfg.allowSend ? "send_not_allowed" : !t.peers.some((p) => p.can("send_draft")) ? "needs_sent_message" : null;
  for (const tool of t.provider === "microsoft" ? ["archive", "star"] : ["archive"]) if (missing && t.can(tool)) t.note(tool, "skipped", missing);
  await send(t);
}

/** One search over every account at once. Only counts are looked at. */
export async function searchAll(accounts, linked) {
  const ready = accounts.filter((a) => a.can("search"));
  if (!ready.length) return;
  const [first] = ready;
  const note = (outcome, cls, ms = 0) => first.run.report.add({ tool: "search", provider: "all", area, outcome, cls, ms, step: "every_account" });
  // The search would also read an account that is not a test account.
  if (accounts.length !== linked) return note("skipped", "account_not_allowed");
  let problem = null;
  const { ok, cls, ms } = await first.attempt("search", { account: "all", query: "in:inbox newer_than:7d", max_results: 1, detail: "compact" }, {
    tries: 2, check: (d) => {
      const absent = ready.find((a) => !d.results.some((r) => r.account === a.alias && Array.isArray(r.threads)));
      const reason = absent && d.errors.find((e) => e.account === absent.alias)?.error;
      problem = absent ? (reason ? classify(reason) : "wrong_result") : null;
      return !absent;
    },
  });
  const found = problem ?? cls;
  note(ok ? "pass" : outcomeOf(found), found, ms);
}
