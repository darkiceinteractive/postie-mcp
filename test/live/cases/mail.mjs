import { outcomeOf } from "../account.mjs";
import { classify, PREFIX, words } from "../lib.mjs";

export const area = "mail";
export const tools = ["list_labels", "create_draft", "search", "get_thread", "update_draft", "delete_draft", "send_draft"];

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
    if (sent) await to.step("search", { query: `in:inbox subject:"${subject}"`, max_results: 5 }, { tries: 12, check: (d) => d.threads.some((x) => x.subject === subject), step: "received" });
  } finally {
    for (const account of new Set([t, to])) await account.purge(await find(account), mine, "cleanup");
  }
}

export async function run(t) {
  await t.step("list_labels", {}, { check: (d) => d.labels.some((l) => /^inbox$/i.test(l.name)) });
  if (t.can("create_draft")) {
    if (t.can("delete_draft")) await drafts(t);
    else t.note("create_draft", "skipped", "no_cleanup");
  }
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
