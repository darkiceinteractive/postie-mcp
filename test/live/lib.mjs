// Pure parts of the live runner: configuration, the safety guard, error classes and the report. No network and no file access.

export const PREFIX = "postie-live-";
/** Valid for every id pattern the server accepts, and never the id of a real item. */
export const INERT_ID = "postie-live-none";
export const AREA_IDS = ["mail", "calendar", "files", "contacts", "tasks", "docs", "sheets", "slides", "chat"];
export const OUTCOMES = ["pass", "fail", "refused", "unsupported", "blocked", "skipped"];

const RUN_NAME = /^postie-live-(\d{14})([a-z]{6})(?![A-Za-z0-9])/;
const LOOPBACK = new Set(["localhost", "127.0.0.1", "[::1]"]);
// A newer run must not remove items of an older run that may still be going.
const LEFTOVER_AGE_MS = 2 * 3_600_000;

/** Carries a class only, never text from the server, so it is always safe to print. */
export class LiveError extends Error {
  constructor(cls) {
    super(cls);
    this.name = "LiveError";
    this.cls = cls;
  }
}

/** The configuration is unsafe or incomplete. Nothing has been sent. */
export class Refusal extends LiveError {}

/** The runner tried something its own rules forbid. A bug in a case, reported as a failure. */
export class SafetyStop extends LiveError {}

export function newRunId(now = new Date()) {
  const letters = Array.from(crypto.getRandomValues(new Uint8Array(6)), (n) => String.fromCharCode(97 + (n % 26))).join("");
  return now.toISOString().replace(/\D/g, "").slice(0, 14) + letters;
}

/** The run id a name was made by, or null when the runner did not make it. */
export function runIdOf(name) {
  const m = RUN_NAME.exec(String(name ?? ""));
  return m ? m[1] + m[2] : null;
}

/** A leftover belongs to a run that started at least two hours ago. */
export function isLeftover(name, now = Date.now()) {
  const id = runIdOf(name);
  if (id === null) return false;
  const started = Date.parse(id.slice(0, 14).replace(/(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)(\d\d)/, "$1-$2-$3T$4:$5:$6Z"));
  return now - started >= LEFTOVER_AGE_MS;
}

const list = (value) => String(value ?? "").split(",").map((s) => s.trim().toLowerCase()).filter(Boolean);

function safelyDecoded(value) {
  try { return decodeURIComponent(value); } catch { return value; }
}

/**
 * The origin to test, or a Refusal. `allowedHosts` holds exact host names, with the port when it is not the default one. `deniedHosts`
 * holds parts of host names that are refused even when they are also on the allowed list.
 */
export function checkTarget(rawUrl, allowedHosts, deniedHosts) {
  const raw = String(rawUrl ?? "").trim();
  if (!raw) throw new Refusal("live_url_missing");
  const denied = list(deniedHosts), seen = `${raw} ${safelyDecoded(raw)}`.toLowerCase();
  if (denied.some((d) => seen.includes(d))) throw new Refusal("live_url_forbidden");
  let url;
  try { url = new URL(raw); } catch { throw new Refusal("live_url_invalid"); }
  if (url.username || url.password || url.search || url.hash) throw new Refusal("live_url_invalid");
  if (!["/", "/mcp", "/mcp/"].includes(url.pathname)) throw new Refusal("live_url_invalid");
  if (denied.some((d) => url.host.toLowerCase().includes(d))) throw new Refusal("live_url_forbidden");
  if (url.protocol !== "https:" && !(url.protocol === "http:" && LOOPBACK.has(url.hostname))) throw new Refusal("live_url_not_https");
  const allowed = list(allowedHosts);
  if (!allowed.length) throw new Refusal("live_allowed_hosts_missing");
  if (allowed.some((h) => h.includes("*") || h.includes("/"))) throw new Refusal("live_allowed_hosts_invalid");
  if (!allowed.includes(url.host.toLowerCase())) throw new Refusal("live_url_not_allowed");
  return url.origin;
}

function wholeNumber(value, fallback, max, cls) {
  if (value === undefined || value === "") return fallback;
  if (!/^\d{1,7}$/.test(value) || Number(value) > max) throw new Refusal(cls);
  return Number(value);
}

export function readConfig(env) {
  const origin = checkTarget(env.LIVE_URL, env.LIVE_ALLOWED_HOSTS, env.LIVE_DENIED_HOSTS);
  const addresses = list(env.LIVE_ALLOWED_ADDRESSES);
  if (!addresses.length) throw new Refusal("live_allowed_addresses_missing");
  if (addresses.some((a) => !/^[^\s@<>,;"*]+@[^\s@<>,;"*]+$/.test(a))) throw new Refusal("live_allowed_addresses_invalid");
  if (!env.LIVE_TOKEN_FILE && !(env.LIVE_CLIENT_ID && env.LIVE_REFRESH_TOKEN)) throw new Refusal("live_credentials_missing");
  return {
    origin,
    hosts: list(env.LIVE_ALLOWED_HOSTS),
    denied: list(env.LIVE_DENIED_HOSTS),
    addresses: new Set(addresses),
    clientId: env.LIVE_CLIENT_ID || "",
    refreshToken: env.LIVE_REFRESH_TOKEN || "",
    tokenFile: env.LIVE_TOKEN_FILE || "",
    expectVersion: env.LIVE_EXPECT_VERSION || "",
    allowSend: env.LIVE_ALLOW_SEND === "1",
    chatSpace: env.LIVE_CHAT_SPACE || "",
    delayMs: wholeNumber(env.LIVE_DELAY_MS, 300, 60_000, "live_delay_invalid"),
    // Zoho Mail allows about 30 requests a minute and one tool call can use several.
    zohoDelayMs: wholeNumber(env.LIVE_ZOHO_DELAY_MS, 4000, 60_000, "live_delay_invalid"),
    pollMs: wholeNumber(env.LIVE_POLL_MS, 5000, 60_000, "live_delay_invalid"),
  };
}

/** Each link a server hands back must point at an allowed host too, in case the address under test is an alias of another server. */
export function checkManageUrl(manageUrl, hosts, denied = []) {
  let url;
  try { url = new URL(manageUrl); } catch { throw new Refusal("server_origin_unknown"); }
  if (denied.some((d) => url.host.toLowerCase().includes(d)) || !hosts.includes(url.host.toLowerCase())) throw new Refusal("server_origin_not_allowed");
}

/**
 * What the runner may change. `id` and `into`, the folder an item is moved to, must each be an item this run made, a leftover the
 * sweeper recognised, or INERT_ID.
 * `name` must start with this run's prefix. Every address in `people` must be allowed. A tool that is not listed is never called.
 */
export const WRITES = {
  create_draft: { name: "subject", people: ["to", "cc", "bcc"] },
  update_draft: { id: "draft_id", name: "subject", people: ["to", "cc", "bcc"] },
  reply_draft: { id: "thread_id" },
  forward_draft: { id: "message_id", people: ["to"] },
  delete_draft: { id: "draft_id" },
  send_draft: { id: "draft_id" },
  archive: { id: "thread_id" },
  mark_read: { id: "thread_id" },
  star: { id: "thread_id" },
  modify_labels: { id: "thread_id" },
  trash: { id: "thread_id" },
  untrash: { id: "thread_id" },
  create_label: { name: "name" },
  create_filter: { name: "subject" },
  create_event: { name: "title", people: ["attendees"] },
  update_event: { id: "event_id", name: "title", people: ["attendees"] },
  delete_event: { id: "event_id" },
  respond_event: { id: "event_id" },
  create_folder: { name: "name" },
  upload_file: { name: "name" },
  rename_file: { id: "file_id", name: "name" },
  move_file: { id: "file_id", into: "folder_id" },
  trash_file: { id: "file_id" },
  share_file: { id: "file_id", people: ["with"] },
  create_contact: { name: "given_name" },
  update_contact: { id: "contact_id", name: "given_name" },
  save_suggested_contact: { id: "contact_id" },
  delete_contact: { id: "contact_id" },
  create_task: { name: "title" },
  update_task: { id: "task_id", name: "title" },
  complete_task: { id: "task_id" },
  delete_task: { id: "task_id" },
  create_task_list: { name: "name" },
  rename_task_list: { id: "list_id", name: "name" },
  delete_task_list: { id: "list_id" },
  create_document: { name: "title" },
  append_document_text: { id: "document_id" },
  replace_document_text: { id: "document_id" },
  create_workbook: { name: "title" },
  append_rows: { id: "workbook_id" },
  write_range: { id: "workbook_id" },
  create_presentation: { name: "title" },
  append_slide: { id: "presentation_id" },
  replace_slide_text: { id: "presentation_id" },
  send_chat_message: { space: "space_id", name: "text" },
  reply_chat_message: { space: "space_id", name: "text" },
};

// A create must carry a name. On a change the name is optional, but a given one must still be ours.
const NAME_REQUIRED = new Set(Object.keys(WRITES).filter((tool) => WRITES[tool].name && !WRITES[tool].id));

/** Whether the call, if the server carried it out, would put something in front of another person. Inert ids reach nobody. */
function reachesPeople(tool, args, self) {
  switch (tool) {
    case "send_draft": return args.draft_id !== INERT_ID;
    case "send_chat_message": case "reply_chat_message": return args.space_id !== INERT_ID;
    case "create_event": return [args.attendees ?? []].flat().some((a) => String(a).toLowerCase() !== self);
    case "update_event": return args.event_id !== INERT_ID && args.attendees !== undefined;
    case "respond_event": return args.event_id !== INERT_ID;
    case "share_file": return !!args.notify;
    default: return false;
  }
}

/**
 * Throws SafetyStop unless the call stays inside the rules. `scope` is { readOnly, prefix, own, addresses, chatSpace, allowSend, self,
 * recipients }. `self` is the account's own address. `recipients` is everyone on the draft that send_draft names.
 * Called for every tool call the cases make, whatever the case itself checked.
 */
export function guard(tool, args, scope) {
  const rule = WRITES[tool];
  if (!rule) {
    if (scope.readOnly) return;
    throw new SafetyStop("unsafe_tool");
  }
  if (String(args.account ?? "all").toLowerCase() === "all") throw new SafetyStop("unsafe_account");
  // A reply goes to whoever wrote the thread, which the arguments do not show.
  if ((tool === "reply_draft" || tool === "forward_draft") && args[rule.id] !== INERT_ID) throw new SafetyStop("unsafe_target");
  for (const field of [rule.id, rule.into]) {
    if (field && args[field] !== INERT_ID && !scope.own.has(args[field])) throw new SafetyStop("unsafe_target");
  }
  if (rule.name) {
    const name = args[rule.name];
    if (name === undefined ? NAME_REQUIRED.has(tool) : !String(name).startsWith(scope.prefix)) throw new SafetyStop("unsafe_name");
  }
  for (const field of rule.people ?? []) {
    const people = args[field] ?? [];
    if (!Array.isArray(people) || people.some((a) => !scope.addresses.has(String(a).toLowerCase()))) throw new SafetyStop("unsafe_recipient");
  }
  if (rule.space && args[rule.space] !== INERT_ID && (!scope.chatSpace || args[rule.space] !== scope.chatSpace)) throw new SafetyStop("unsafe_space");
  if (!scope.allowSend && reachesPeople(tool, args, scope.self)) throw new SafetyStop("send_not_allowed");
  if (tool === "send_draft" && args.draft_id !== INERT_ID) {
    const people = scope.recipients ?? [];
    if (!people.length || people.some((a) => !scope.addresses.has(String(a).toLowerCase()))) throw new SafetyStop("unsafe_recipient");
  }
}

/** Whether a failed change may still have been carried out: a timeout, a transport error or an answer that could not be read. */
export const isUnclear = (cls) => /^(?:provider_timeout|provider_5\d\d|http_(?:timeout|unreachable|5\d\d)|unconfirmed|bad_response|rpc_\d+|unexpected_error|tool_error|wrong_result)$/.test(cls);

/** Turns a tool's error text into a class. The text itself goes no further. */
export function classify(text) {
  const t = String(text ?? "");
  if (/switched off/.test(t)) return "switched_off";
  if (/needs the .{1,40} switch/.test(t)) return "needs_invites";
  if (/reauth_needed|must be linked again/.test(t)) return "needs_relink";
  if (/needs_scopes|has not granted/.test(t)) return "needs_permission";
  if (/is not available for (?:Google|Microsoft|Zoho) accounts|is unavailable for this account|Chat is unavailable until|feature is not installed|work or school storage|not available in this data centre/.test(t)) return "unsupported";
  if (/^Invalid arguments/.test(t)) return "invalid_args";
  if (/^Unknown tool/.test(t)) return "unknown_tool";
  if (/^No account matches/.test(t)) return "unknown_account";
  if (/timed out/i.test(t)) return "provider_timeout";
  if (/limit of 30 requests|rate.?limit|too many requests|\b429\b/i.test(t)) return "rate_limited";
  if (/budget|request limits?\b/i.test(t)) return "request_budget";
  const status = /(?:error|status|answered|failed|refused|Zoho [A-Za-z]+|\() ?\(?([45]\d\d)\b/.exec(t)?.[1];
  if (status === "404" || status === "410") return "not_found";
  if (status) return `provider_${status}`;
  if (/did not confirm|was not confirmed|uncertain|may have been/i.test(t)) return "unconfirmed";
  if (/not found|could not find|no such|did not return the requested|has been deleted|was deleted/i.test(t)) return "not_found";
  if (/^Unexpected error/.test(t)) return "unexpected_error";
  return "tool_error";
}

/** Worth another try when the call only reads: a new item may not be indexed yet, or the provider is briefly busy. */
export const isTransient = (cls) => cls === "not_found" || cls === "rate_limited" || cls === "provider_timeout" || cls === "http_429" || /^(?:provider|http)_5\d\d$/.test(cls);

/** Seconds or an HTTP date, as milliseconds. Null when absent or unreadable. */
export function retryAfterMs(value, now = Date.now()) {
  if (!value) return null;
  if (/^\d+$/.test(value.trim())) return Number(value) * 1000;
  const at = Date.parse(value);
  return Number.isNaN(at) ? null : Math.max(0, at - now);
}

/** What postie_status says about a tool, as the outcome when the tool cannot be exercised. Null means it can be called. */
export function outcomeForState(state) {
  switch (state) {
    case "ready": case "off": return null;
    case "sign_in": return { outcome: "blocked", cls: "needs_relink" };
    case "permission": return { outcome: "blocked", cls: "needs_permission" };
    case "unavailable": return { outcome: "unsupported", cls: "unsupported" };
    case "not_installed": return { outcome: "unsupported", cls: "not_installed" };
    case "preview_only": return { outcome: "unsupported", cls: "preview_only" };
    default: return { outcome: "fail", cls: "unknown_state" };
  }
}

/** Removes the marker lines the server puts around third-party text. */
export function unwrap(text) {
  const m = /^<<<UNTRUSTED_[A-Z_]+[^\n]*\n(?:Third-party text\. [^\n]*\n)?([\s\S]*)\n<<<END_UNTRUSTED_[A-Z_]+>>>$/.exec(String(text ?? ""));
  return m ? m[1] : String(text ?? "");
}

/** Providers reflow whitespace and may add tags, so text is compared by its words. */
export const words = (text) => unwrap(text).replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();

/** Cells as text without trailing blank rows or columns: some providers return numbers as text and pad the rectangle. */
export function cells(values) {
  const rows = (values ?? []).map((row) => {
    const out = row.map((v) => (v === null || v === undefined ? "" : String(v)));
    while (out.length && out[out.length - 1] === "") out.pop();
    return out;
  });
  while (rows.length && !rows[rows.length - 1].length) rows.pop();
  return rows;
}

export const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

/** Arguments that pass the server's schema and touch nothing: inert ids, this run's prefix and the account's own address. */
export function inertArgs(tool, schema, { alias, address, prefix, now = Date.now() }) {
  const name = `${prefix} gate`;
  const day = (n) => new Date(now + n * 86_400_000).toISOString().replace(/\.\d{3}Z$/, "Z");
  const known = {
    account: alias, to: [address], with: [address], attendees: [address], subject: name, title: name, name, given_name: name, text: name,
    body: "gate check", content: "gate check", query: PREFIX.slice(0, -1), start: day(1), end: day(2), duration_minutes: 30, range: "A1:A1", sheet: "Sheet1",
    values: [["gate"]], match: "gate", find: "gate", replacement: "gate", replace: "gate", revision: "none", expected_count: 0, response: "accept",
  };
  const args = {};
  for (const field of schema?.required ?? []) {
    const type = schema.properties?.[field] ?? {};
    if (field in known) args[field] = known[field];
    else if (/_id$/.test(field)) args[field] = INERT_ID;
    else if (Array.isArray(type.enum)) args[field] = type.enum[0];
    else if (type.type === "boolean") args[field] = false;
    else if (type.type === "integer" || type.type === "number") args[field] = type.minimum ?? 1;
    else args[field] = "gate";
  }
  // Rules the schema cannot say: at least one field to set or change.
  if (tool === "create_contact" || tool === "update_contact") args.given_name = name;
  if (tool === "update_event" || tool === "update_task") args.title = name;
  if (tool === "create_filter") args.subject = name;
  return { account: alias, ...args };
}

const token = (value) => (/^[a-z0-9_>:-]{1,80}$/i.test(String(value)) ? String(value) : "invalid");

/** Collects results. Every value is a fixed word, a number or a tool name, so nothing from an account can reach the file. */
export class Report {
  constructor(runId, now = () => Date.now()) {
    this.runId = runId;
    this.now = now;
    this.started = now();
    this.version = "";
    this.sweep = { found: 0, removed: 0, left: 0 };
    this.results = [];
    this.tools = [];
    this.manual = [];
  }

  /** An item no tool could remove. Only a name the runner made up is kept. */
  leftBehind(kind, name, account = null) {
    const safe = runIdOf(name) === null ? "unnamed" : String(name).replace(/[^a-z0-9 .-]/gi, "").slice(0, 80);
    this.manual.push({ kind: token(kind), name: safe, ...(account ? { account } : {}) });
  }

  add({ tool, provider, area, outcome, cls = null, ms = 0, account = null, step = null }) {
    if (!OUTCOMES.includes(outcome)) throw new LiveError("bad_outcome");
    const row = {
      tool: token(tool), provider: token(provider), area: token(area), outcome, duration_ms: Math.max(0, Math.round(ms)),
      error_class: outcome === "pass" ? null : token(cls ?? "unspecified"),
      ...(account ? { account } : {}), ...(step ? { step: token(step) } : {}),
    };
    this.results.push(row);
    return row;
  }

  has(tool, account, area) {
    return this.results.some((r) => r.tool === tool && r.account === account && r.area === area);
  }

  counts() {
    return Object.fromEntries(OUTCOMES.map((o) => [o, this.results.filter((r) => r.outcome === o).length]));
  }

  exitCode() {
    const n = this.counts();
    return n.fail ? 1 : n.blocked ? 2 : 0;
  }

  json() {
    const called = new Set(this.results.filter((r) => ["pass", "fail", "refused"].includes(r.outcome)).map((r) => r.tool));
    return {
      schema: 1,
      scope: "Disposable test accounts only. This does not describe any other account, tenant or region.",
      run_id: this.runId,
      server_version: /^[0-9A-Za-z.+-]{1,40}$/.test(this.version) ? this.version : "",
      started: new Date(this.started).toISOString(),
      duration_ms: this.now() - this.started,
      exit_code: this.exitCode(),
      counts: this.counts(),
      sweep: this.sweep,
      manual_cleanup: this.manual,
      tools_not_exercised: this.tools.filter((t) => !called.has(t)).map(token).sort(),
      results: this.results,
    };
  }

  summary() {
    const out = this.json();
    const providers = [...new Set(this.results.map((r) => r.provider))];
    const width = Math.max(8, ...providers.map((p) => p.length));
    const line = (label, values) => `${label.padEnd(width)}  ${values.map((v) => String(v).padStart(13)).join("")}`;
    const rows = providers.map((p) => line(p, OUTCOMES.map((o) => this.results.filter((r) => r.provider === p && r.outcome === o).length)));
    const grouped = new Map();
    for (const r of this.results.filter((x) => ["fail", "blocked", "skipped"].includes(x.outcome))) {
      const key = `${r.outcome.padEnd(8)} ${r.provider} ${r.area} ${r.tool}: ${r.error_class}`;
      grouped.set(key, (grouped.get(key) ?? 0) + 1);
    }
    const order = (s) => ["fail", "blocked", "skipped"].findIndex((o) => s.startsWith(o));
    const notes = [...grouped].sort(([a], [b]) => order(a) - order(b) || a.localeCompare(b)).map(([k, n]) => (n > 1 ? `${k} (${n} times)` : k));
    return [
      `Postie ${out.server_version || "unknown version"}, run ${out.run_id}, ${Math.round(out.duration_ms / 1000)} s, disposable accounts only`,
      line("provider", OUTCOMES), ...rows, line("total", OUTCOMES.map((o) => out.counts[o])),
      `Leftovers from earlier runs: ${out.sweep.found} found, ${out.sweep.removed} removed, ${out.sweep.left} left`,
      ...notes,
      ...out.manual_cleanup.map((m) => `Remove by hand: ${m.kind} "${m.name}"${m.account ? `, account ${m.account}` : ""}`),
      `Tools not exercised: ${out.tools_not_exercised.length}`,
      `Exit code ${out.exit_code}`,
    ].join("\n");
  }
}
