// One linked test account. Cases call tools only through this class, which applies the safety guard, records outcomes and undoes what was made.
import { guard, INERT_ID, isTransient, isUnclear, LiveError, outcomeForState, unwrap } from "./lib.mjs";

/** The run was interrupted. Cleanup still runs. */
export class Stopped extends LiveError {}

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const BLOCKED = new Set(["needs_relink", "needs_permission"]);
/** How a failed call counts: something for the owner to do, something the provider lacks, a send that was not asked for, or a failure. */
export const outcomeOf = (cls) => (BLOCKED.has(cls) ? "blocked" : cls === "unsupported" ? "unsupported" : cls === "send_not_allowed" ? "skipped" : "fail");
const classOf = (error) => (error instanceof LiveError ? error.cls : "unexpected_error");
/** The name a create gave its item, to tell a person what to remove. */
const nameIn = (args) => args.name ?? args.subject ?? args.title ?? args.given_name ?? args.text;
/** What a removal tool removes. */
const kindOf = (tool) => (tool === "trash" ? "thread" : tool.replace(/^(?:delete|trash)_/, ""));

export class Account {
  #own = new Set();
  #undo = [];
  /** Draft id to its thread and the addresses it was given. Bcc is only known from here. */
  #drafts = new Map();

  /** `run` is shared by all accounts: { client, report, cfg, tools, prefix, control }, and testSpace once a chat space is proven. */
  constructor(run, { alias, address, provider, index, states }) {
    this.run = run;
    this.alias = alias;
    this.address = address;
    this.provider = provider;
    this.index = index;
    this.states = states;
    this.area = "";
    this.peers = [];
  }

  get prefix() { return this.run.prefix; }
  get cfg() { return this.run.cfg; }
  /** A linked test account other than this one, for a share or an invitation. */
  get other() { return this.peers.find((p) => p.address !== this.address) ?? null; }

  state(tool) { return this.states[tool] ?? "not_installed"; }
  can(tool) { return this.state(tool) === "ready"; }
  isOff(tool) { return this.state(tool) === "off"; }
  own(...ids) { for (const id of ids) if (typeof id === "string" && id) this.#own.add(id); }

  note(tool, outcome, cls = null, ms = 0, step = null) {
    this.run.report.add({ tool, provider: this.provider, area: this.area, outcome, cls, ms, account: this.index, step });
  }

  /** The only way a case reaches the server. */
  async raw(tool, args, cleanup = false) {
    const { client, tools, cfg, control, prefix } = this.run;
    if (control.stopped && !cleanup) throw new Stopped("interrupted");
    const def = tools.get(tool);
    if (!def) return { ok: false, cls: "unknown_tool" };
    const readOnly = def.annotations?.readOnlyHint === true;
    const full = { account: this.alias, ...args };
    const recipients = tool === "send_draft" && cfg.allowSend && full.draft_id !== INERT_ID ? await this.#recipients(full.draft_id, cleanup) : undefined;
    guard(tool, full, { readOnly, prefix, own: this.#own, addresses: cfg.addresses, chatSpace: this.run.testSpace ?? "", allowSend: cfg.allowSend, self: this.address, recipients });
    client.delayMs = this.provider === "zoho" ? cfg.zohoDelayMs : cfg.delayMs;
    const reply = await client.callTool(tool, full, readOnly);
    if (reply.ok && (tool === "create_draft" || tool === "update_draft")) this.#remember(full, reply.data);
    return reply;
  }

  #remember(args, data) {
    const old = this.#drafts.get(args.draft_id);
    const people = [...(old?.people ?? []), ...["to", "cc", "bcc"].flatMap((field) => args[field] ?? [])];
    if (data?.draft_id) this.#drafts.set(data.draft_id, { threadId: data.thread_id ?? old?.threadId, people });
  }

  /** Everyone on a draft, as the server shows it now and as it was written. Empty when that cannot be established. */
  async #recipients(draftId, cleanup) {
    const draft = this.#drafts.get(draftId);
    if (!draft?.threadId) return [];
    const { ok, data } = await this.attempt("get_thread", { thread_id: draft.threadId }, { tries: 3, check: (d) => d.messages.length > 0, cleanup });
    if (!ok) return [];
    const shown = [];
    for (const header of data.messages.flatMap((m) => [m.to, m.cc]).filter(Boolean)) {
      const found = String(header).match(/[^\s@<>,;:"]+@[^\s@<>,;:"]+/g);
      if (!found) return [];
      shown.push(...found);
    }
    return shown.length ? [...shown, ...draft.people] : [];
  }

  /**
   * Proves that the configured chat space was set aside for testing: its title, as this account lists it, starts with postie-live.
   * Nothing can be posted anywhere until this has succeeded. Members are not checked. Returns null, or why the space may not be used.
   */
  async proveChatSpace() {
    const id = this.cfg.chatSpace;
    if (!this.can("list_chat_spaces")) return "chat_space_unverified";
    for (const kind of id.startsWith("channel:") ? ["channel"] : ["chat", "channel"]) {
      const { ok, data } = await this.attempt("list_chat_spaces", { kind, max_results: 50 }, { check: (d) => Array.isArray(d.items) });
      const space = ok ? data.items.find((s) => s.space_id === id) : undefined;
      if (!space) continue;
      if (!unwrap(space.title ?? "").trim().toLowerCase().startsWith("postie-live")) return "chat_space_not_test";
      this.run.testSpace = id;
      return null;
    }
    return "chat_space_unverified";
  }

  /**
   * Calls a tool and checks the answer, without recording. `check` returns true when the answer is right. `tries` above 1 repeats a read
   * until it is. `undo` says how to remove what was made; it is kept before the answer is checked, so a wrong answer is still cleaned up.
   */
  async attempt(tool, args, { check, tries = 1, undo, cleanup = false } = {}) {
    const started = Date.now();
    const done = (ok, cls, data = null) => ({ ok, cls, data, ms: Date.now() - started });
    for (let n = 1; ; n++) {
      let cls;
      try {
        const reply = await this.raw(tool, args, cleanup);
        if (reply.ok) {
          if (undo) this.defer({ name: nameIn(args), ...undo(reply.data) });
          if (!check || check(reply.data) === true) return done(true, null, reply.data);
          cls = "wrong_result";
        } else cls = reply.cls;
      } catch (error) {
        if (error instanceof Stopped) throw error;
        cls = error instanceof TypeError ? "wrong_result" : classOf(error);
      }
      if (n >= tries || !(cls === "wrong_result" || isTransient(cls))) return done(false, cls);
      await sleep(this.cfg.pollMs);
    }
  }

  /** An attempt that is recorded. Returns the answer, or null when the tool is not ready or did not do its job. */
  async step(tool, args, options = {}) {
    if (!this.can(tool)) return null;
    const { ok, cls, data, ms } = await this.attempt(tool, args, options);
    if (!ok || !options.quiet) this.note(tool, ok ? "pass" : outcomeOf(cls), cls, ms, options.step ?? null);
    return ok ? data : null;
  }

  /** Passes when the item can no longer be read. */
  async gone(tool, args, step = "gone") {
    if (!this.can(tool)) return;
    const started = Date.now();
    let cls;
    for (let n = 1; ; n++) {
      ({ cls } = await this.attempt(tool, args));
      if (cls === "not_found" || n >= 4) break;
      await sleep(this.cfg.pollMs);
    }
    const ok = cls === "not_found";
    this.note(tool, ok ? "pass" : "fail", ok ? null : cls ?? "still_there", Date.now() - started, step);
  }

  /**
   * Expects a refusal by the server's own switches. `verify` then confirms, by reading, that nothing changed, and removes what it finds.
   * When the call goes through instead, `undo` removes what it made. `kind` names what a person must remove if that is not possible,
   * and `name` what it is called when the arguments do not say. Unless it is `findable` by a later search, it is also listed when the
   * answer leaves open whether it was made.
   */
  async refused(tool, args, { expect = "switched_off", verify, undo, kind, name = nameIn(args), findable = !!undo, step = "gate" } = {}) {
    const { ok, cls, data, ms } = await this.attempt(tool, args);
    if (cls === "send_not_allowed") return this.note(tool, "skipped", cls, ms, step);
    let checked = false, changed = false;
    try {
      if (ok) this.note(tool, "fail", "gate_open", ms, step);
      else if (cls !== expect) this.note(tool, BLOCKED.has(cls) ? "blocked" : "fail", cls, ms, step);
      else {
        checked = true;
        changed = !!verify && !(await verify());
        this.note(tool, changed ? "fail" : "refused", changed ? "side_effect" : cls, ms, step);
      }
    } finally {
      if (ok) await this.#removeProbe(data, undo, kind, name);
      else if (kind && !findable && (changed || isUnclear(cls))) this.run.report.leftBehind(kind, name, this.index);
      // An unclear answer may still have made something.
      if (!checked && verify) await verify();
    }
  }

  async #removeProbe(data, undo, kind, name) {
    let entry = null;
    // An answer without the expected id leaves the item to be named below.
    try { entry = undo?.(data) ?? null; } catch (error) { if (!(error instanceof TypeError)) throw error; }
    if (entry?.id) {
      this.defer({ name, ...entry });
      const removed = await this.undo(entry.id, { step: "cleanup" });
      this.forget(entry.id);
      if (removed) return;
    }
    if (kind) this.run.report.leftBehind(kind, name, this.index);
  }

  /** `entry` is { id, tool, args, check?, name? }. The id becomes one this run may change. */
  defer(entry) {
    this.own(entry.id);
    this.#undo.push(entry);
  }

  /** For an id that changed, as when a provider replaces a draft on update. */
  replaceUndo(id, entry) {
    const name = this.#undo.find((e) => e.id === id)?.name;
    this.#undo = this.#undo.filter((e) => e.id !== id);
    this.defer({ name, ...entry });
  }

  /** For an item that another step has already used up. */
  forget(id) { this.#undo = this.#undo.filter((e) => e.id !== id); }

  /** Removes one item now. It stays on the list when that fails, so finish() tries once more. */
  async undo(id, options = {}) {
    const entry = this.#undo.find((e) => e.id === id);
    if (!entry) return false;
    const done = await this.step(entry.tool, entry.args, { check: entry.check, cleanup: true, ...options });
    if (done) this.#undo = this.#undo.filter((e) => e !== entry);
    return done !== null;
  }

  /** Removes whatever is left, newest first. Runs after every case, also after a failure or an interruption. */
  async finish(quiet = false) {
    const left = [...this.#undo].reverse();
    for (const entry of left) {
      if (!(await this.undo(entry.id, { step: "cleanup", quiet }))) this.run.report.leftBehind(kindOf(entry.tool), entry.name ?? this.prefix, this.index);
    }
    this.#undo = [];
  }

  /**
   * Removes the found items that `matches` accepts. Each item is { id, name, tool, args, guests? }. What is not removed is listed for a
   * person, including an item whose removal would notify its guests while sending is not allowed.
   */
  async purge(items, matches, step) {
    const wanted = items.filter((i) => matches(i.name));
    let removed = 0;
    for (const item of wanted) {
      this.own(item.id);
      const held = !this.cfg.allowSend && !!(await item.guests?.());
      if (!held && (await this.step(item.tool, item.args, { cleanup: true, step }))) removed++;
      else this.run.report.leftBehind(kindOf(item.tool), item.name, this.index);
    }
    return { found: wanted.length, removed };
  }

  /** Records every listed tool that cannot run here, before the case starts. */
  noteUnavailable(tools) {
    for (const tool of tools) {
      const why = this.run.tools.has(tool) ? outcomeForState(this.state(tool)) : { outcome: "unsupported", cls: "not_installed" };
      if (why) this.note(tool, why.outcome, why.cls);
    }
  }

  /** Records every listed tool that was ready but not called, so a gap is never silent. */
  noteNotReached(tools) {
    for (const tool of tools) if (this.can(tool) && !this.run.report.has(tool, this.index, this.area)) this.note(tool, "skipped", "not_reached");
  }
}
