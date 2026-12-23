#!/usr/bin/env node
// Connect, disconnect and permission matrix: links, unlinks and relinks accounts and calls every tool in every permission state through
// the real HTTP and MCP surface of the real Worker, with fake providers. Expectations come from GET /api/state, so a new tool or area is
// covered without editing this file. --live runs a much smaller, reduce-only check against a loopback server. See docs/live-tests.md.
import assert from "node:assert/strict";
import { mkdir, readFile, rename, rm, writeFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { parseArgs } from "node:util";
import { isMainThread, parentPort, Worker, workerData } from "node:worker_threads";
import { build } from "esbuild";
import { checkManageUrl, inertArgs, LiveError, newRunId, readConfig, Refusal } from "./lib.mjs";
import { McpClient } from "./mcp.mjs";
import { approve, buildLocal, linkAccount, loadFakes, root, setSwitch, startWorker } from "./local-server.mjs";

const PROVIDERS = ["google", "microsoft", "zoho"];
const SECTIONS = ["lifecycle", "areas", "switches", "accounts", "connectors"];
const DAY_MS = 24 * 3_600_000;
const CONCURRENCY = 12;
/** Groups that must never start switched on. A safety pin, so turning one on by default fails even though /api/state would agree. */
const MUST_START_OFF = (id) => ["send", "settings", "invite", "share", "chat_send"].includes(id) || /_(replace|delete)$/.test(id);
/**
 * Product faults that are accepted for now, one exact case at a time: "provider tool" and the consent sets (the services= label) under
 * which it runs although its area needs permission. Each case must be seen exactly once, so a new one fails and a fixed one is flagged.
 */
const KNOWN = [
  { reason: "Microsoft Docs or Slides consent grants Files.Read and gate() in src/hub.ts checks only the tool's scope, so file and workbook reads run while their area shows as needing permission",
    cases: {
      "microsoft search_files": "docs slides",
      "microsoft list_folder": "docs slides",
      "microsoft get_file": "docs slides",
      "microsoft read_file": "docs slides",
      "microsoft get_workbook": "docs slides",
      "microsoft export_workbook": "docs slides",
      "microsoft find_person(files)": "docs slides",
    } },
  { reason: "Google Docs, Sheets or Slides consent includes drive.readonly and gate() in src/hub.ts checks only the tool's scope, so Drive reads run while Files shows as needing permission",
    cases: {
      "google search_files": "docs sheets slides",
      "google list_folder": "docs sheets slides",
      "google get_file": "docs sheets slides",
      "google read_file": "docs sheets slides",
      "google find_person(files)": "docs sheets slides",
    } },
  { reason: "the Google export tools need only drive.readonly, so Files, Docs, Sheets or Slides consent runs them while their own area shows as needing permission",
    cases: {
      "google export_document": "files sheets slides",
      "google export_workbook": "files docs slides",
      "google export_presentation": "files docs sheets",
    } },
];
const knownLines = (known) => Object.entries(known.cases).flatMap(([who, consents]) => {
  const [provider, tool] = who.split(" ");
  return consents.split(" ").map((consent) => `${provider}/A/${tool}/services=${consent}: expected permission got reached`);
});
/** Listed by /mcp beside the tools /api/state names. */
const DISCOVERY_TOOLS = ["find_person", "postie_status"];
/** The read find_person makes for each of its areas. */
const PERSON_TOOLS = { contacts: "search_contacts", mail: "search", calendar: "list_events", files: "search_files" };
/** update_event on Zoho refuses any guest list itself, whatever the switches say. */
const ZOHO_NO_GUEST_CHANGE = "Zoho cannot safely replace attendees";

// ---- Expectations, from /api/state alone

const OPTIONAL = "reached or permission";
const toolOn = (account, tool) => account.groups[tool.group] === true && account.tools[tool.name] !== false;

/** The consents of their own within an area, such as mail settings or Zoho task changes. */
const extrasOf = (state, provider, areaId) => state.services.filter((s) => s.areaId === areaId && s.id !== areaId && s.providers.includes(provider));

/**
 * `accountless` is the set of tool names whose input has no account. /api/state does not say which tools need which extra consent, so a tool
 * is `OPTIONAL` (refused or run) where an area is granted without one of them, or one of them without its area. `extraConsents` proves each.
 */
function expected(state, account, tool, accountless) {
  if (accountless.has(tool.name)) return !state.accounts.length || state.accounts.some((a) => toolOn(a, tool)) ? "ok" : "off";
  if (!tool.providers.includes(account.provider)) return "unsupported";
  const area = state.areas.find((a) => a.tools.includes(tool.name));
  const access = account.areas.find((a) => a.id === area.id).state;
  if (access === "unavailable") return "unsupported";
  if (!toolOn(account, tool)) return "off";
  const extras = extrasOf(state, account.provider, area.id);
  if (access === "needs_permission") return extras.some((s) => account.services[s.id]) ? OPTIONAL : "permission";
  return extras.every((s) => account.services[s.id]) ? "reached" : OPTIONAL;
}

/**
 * What the server did, from its answer and the provider requests the call caused. A refusal must cause none at all (`total`), and only a
 * request other than a token one (`data`) counts as reaching the provider.
 */
function outcomeOf({ isError, text }, total, data) {
  const refusal =
    /switched off/.test(text) ? "off"
    : /needs_scopes|has not granted/.test(text) ? "permission"
    : /is not available for (?:Google|Microsoft|Zoho) accounts|is unavailable|Chat is unavailable/.test(text) ? "unsupported"
    : /needs the .{1,40} switch/.test(text) ? "invites"
    : /^No accounts? (?:matches|are linked)/.test(text) ? "no_account"
    : /^Invalid arguments|^Input validation error/.test(text) ? "invalid_arguments"
    : /not found|Unknown tool/i.test(text) && isError && /tool/i.test(text) ? "unknown_tool"
    : null;
  if (isError && refusal) return total ? `${refusal} after ${total} provider requests` : refusal;
  if (data) return "reached";
  return isError ? `error without a provider request (${text.slice(0, 160)})` : "ok";
}

/** The mailboxes whose access token a call's provider requests carried. */
const mailboxes = (made) => [...new Set(made.filter((r) => !r.token && r.mailbox).map((r) => r.mailbox))].sort();

// ---- Arguments, from the input schema tools/list gives

const BY_PROVIDER = {
  google: { space_id: ["spaces/AAA"], thread_id: ["spaces/AAA/threads/T1", "t1"], message_id: ["spaces/AAA/messages/M1", "m1"], contact_id: ["people/c123", "otherContacts/c123"] },
  microsoft: { space_id: ["chat:abc", "channel:team:chan"], thread_id: ["t1"], message_id: ["m1"] },
  zoho: { space_id: ["cliq:CT_1"], thread_id: ["CT_1-T-1", "7001"], message_id: ["1_1", "201"], draft_id: ["1002_201"], contact_id: ["123"], task_id: ["123"], list_id: ["123"] },
};
const BY_NAME = {
  to: [["recipient@example.test"], "recipient@example.test"], from: ["person@example.test"], with: [["reader@example.test"]], attendees: [["guest@example.test"]], emails: [["person@example.test"]],
  start: ["2026-12-15T09:00:00Z"], end: ["2026-12-15T10:00:00Z"], due: ["2026-12-15"], timezone: ["UTC"],
  kind: ["chat", "channel"], range: ["A1:A1"], values: [[["test"]]], since_minutes: [60], expected_count: [1],
  content: ["dGV4dA=="], email: ["person@example.test"], query: ["sample"], name: ["sample"], title: ["sample"],
};

function fromSchema(s) {
  if (!s) return "sample";
  if (s.const !== undefined) return s.const;
  if (s.enum) return s.enum[0];
  if (s.anyOf || s.oneOf) return fromSchema((s.anyOf ?? s.oneOf)[0]);
  if (s.type === "boolean") return true;
  if (s.type === "integer" || s.type === "number") return s.minimum ?? 1;
  if (s.type === "array") return Array.from({ length: Math.max(1, s.minItems ?? 1) }, () => fromSchema(s.items));
  if (s.type === "object") return Object.fromEntries((s.required ?? []).map((k) => [k, fromSchema(s.properties?.[k])]));
  return "sample";
}

/** Argument sets to try, without the account: the required properties, then with one or two more, then all of them. */
function* argumentVariants(schema, provider) {
  const props = schema.properties ?? {};
  const samples = (key) => {
    const named = (BY_PROVIDER[provider][key] ?? BY_NAME[key] ?? []).filter((v) => props[key]?.type !== "string" || typeof v === "string");
    return named.length ? named : [fromSchema(props[key])];
  };
  const keys = Object.keys(props).filter((key) => key !== "account");
  const base = Object.fromEntries((schema.required ?? []).filter((key) => key !== "account").map((key) => [key, samples(key)[0]]));
  yield base;
  const singles = keys.flatMap((key) => samples(key).filter((v) => base[key] !== v).map((v) => ({ [key]: v })));
  for (const one of singles) yield { ...base, ...one };
  yield { ...Object.fromEntries(keys.map((key) => [key, samples(key)[0]])), ...base };
  for (const [i, one] of singles.entries()) for (const two of singles.slice(i + 1)) yield { ...base, ...one, ...two };
}

// ---- One provider on its own Worker

class Tally {
  checks = 0;
  byProvider = {};
  mismatches = [];
  cells = new Map();

  equal(provider, account, tool, state, want, got) {
    this.checks++;
    this.byProvider[provider] = (this.byProvider[provider] ?? 0) + 1;
    if (want !== got) this.mismatches.push(`${provider}/${account}/${tool}/${state}: expected ${want} got ${got}`);
  }

  count(provider, area, outcome) {
    const key = `${provider} ${area} ${outcome}`;
    this.cells.set(key, (this.cells.get(key) ?? 0) + 1);
  }
}

async function pool(items, size, task) {
  const out = new Array(items.length);
  let next = 0;
  await Promise.all(Array.from({ length: size }, async () => {
    while (next < items.length) {
      const i = next++;
      out[i] = await task(items[i]);
    }
  }));
  return out;
}

class Harness {
  constructor(provider, built, tally, verbose) {
    Object.assign(this, { provider, built, tally, verbose, zuid: 7000, path: "" });
  }

  async start() {
    this.fakes = await loadFakes(this.built.scratch, this.provider);
    // The Worker logs each provider failure the fakes are made to give.
    const quiet = this.verbose ? {} : { log: () => {}, handleRuntimeStdio: (out, err) => { out.resume(); err.resume(); } };
    this.server = await startWorker({ ...this.built, fakes: this.fakes }, quiet);
    this.client = await this.signIn();
    const state = await this.state();
    this.tools = state.tools;
    this.listed = new Map((await this.client.listTools()).map((t) => [t.name, t]));
    const named = [...this.tools.map((t) => t.name), ...DISCOVERY_TOOLS];
    this.tally.equal(this.provider, "none", "(tools/list)", "listed by /mcp but not in /api/state", "", [...this.listed.keys()].filter((t) => !named.includes(t)).sort().join(" "));
    this.tally.equal(this.provider, "none", "(tools/list)", "in /api/state or discovery but not listed by /mcp", "", named.filter((t) => !this.listed.has(t)).sort().join(" "));
    this.accountless = new Set(this.tools.filter((t) => !this.listed.get(t.name)?.inputSchema.properties?.account).map((t) => t.name));
    this.services = state.services.filter((s) => s.providers.includes(this.provider)).map((s) => s.id);
    this.args = new Map();
  }

  /** An MCP client signed in through the real OAuth routes. `this.path` moves it to an area's connector address. */
  async signIn() {
    const { origin } = this.server, redirect = "http://127.0.0.1:1/callback", verifier = "v".repeat(64);
    const post = async (path, type, body) => (await fetch(origin + path, { method: "POST", headers: { "content-type": type }, body })).json();
    const { client_id } = await post("/oauth/register", "application/json", JSON.stringify({ client_name: "Postie matrix", redirect_uris: [redirect], grant_types: ["authorization_code", "refresh_token"], response_types: ["code"], token_endpoint_auth_method: "none" }));
    const challenge = Buffer.from(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))).toString("base64url");
    const back = await approve(origin, `${origin}/authorize?${new URLSearchParams({ response_type: "code", client_id, redirect_uri: redirect, scope: "mcp", state: "matrix", resource: `${origin}/mcp`, code_challenge: challenge, code_challenge_method: "S256" })}`);
    const grant = await post("/oauth/token", "application/x-www-form-urlencoded", new URLSearchParams({ grant_type: "authorization_code", code: back.searchParams.get("code"), redirect_uri: redirect, client_id, code_verifier: verifier, resource: `${origin}/mcp` }).toString());
    const client = new McpClient({ origin, clientId: client_id, refreshToken: grant.refresh_token, delayMs: 0, fetcher: (url, init) => fetch(url === `${origin}/mcp` ? url + this.path : url, init) });
    await client.signIn();
    await client.initialize();
    return client;
  }

  async state() {
    const response = await this.server.jar.go("/api/state");
    assert.equal(response.status, 200);
    return response.json();
  }

  email(name) { return `${this.provider}-${name.toLowerCase()}@example.test`; }

  async link(name, services = this.services) {
    const email = this.email(name);
    await linkAccount(this.server, this.fakes, { provider: this.provider, email, services, zuid: this.zuid++ });
    const account = (await this.state()).accounts.find((a) => a.email === email);
    return { ...account, name };
  }

  async unlink(account) {
    const response = await this.server.jar.go(`/api/accounts/${encodeURIComponent(account.sub)}`, { method: "DELETE", headers: { origin: this.server.origin } });
    assert.equal(response.status, 200);
    return response.json();
  }

  async unlinkAll() {
    for (const account of (await this.state()).accounts) await this.unlink(account);
  }

  async switch(account, change, on) {
    const response = await setSwitch(this.server.jar, this.server.origin, account.sub, { ...change, on });
    assert.equal(response.status, 200);
  }

  async allGroupsOn(account) {
    for (const group of (await this.state()).groups) if (account.groups[group.id] !== true) await this.switch(account, { group: group.id }, true);
  }

  async rpc(tool, args) {
    try {
      const result = await this.client.rpc("tools/call", { name: tool, arguments: args });
      return { isError: !!result.isError, text: result.content?.[0]?.text ?? "" };
    } catch (error) {
      if (!(error instanceof LiveError)) throw error;
      return { isError: true, text: `tool call failed: ${error.cls}` };
    }
  }

  argsFor(tool, ref) {
    const args = this.args.get(tool.name) ?? {};
    return this.accountless.has(tool.name) ? args : { ...args, account: ref };
  }

  /** One call on its own, so every provider request seen while it ran is its own. */
  async call(tool, ref, args = this.argsFor(tool, ref)) {
    const before = this.fakes.requests.length;
    const result = await this.rpc(tool.name, args);
    const made = this.fakes.requests.slice(before);
    return { ...result, made, outcome: outcomeOf(result, made.length, made.filter((r) => !r.token).length) };
  }

  /** Finds, per tool, arguments that reach the provider when everything is allowed. A refusal proven with them is not a rejected argument. */
  async discover(account) {
    const state = await this.state();
    const now = state.accounts.find((a) => a.sub === account.sub);
    for (const tool of this.tools) {
      if (this.args.has(tool.name) || this.accountless.has(tool.name)) continue;
      // An unsupported tool only needs arguments its input accepts, so that the refusal is about the provider.
      const reaches = expected(state, now, tool, this.accountless) === "reached";
      for (const args of argumentVariants(this.listed.get(tool.name).inputSchema, this.provider)) {
        const { outcome } = await this.call(tool, account.alias, { ...args, account: account.alias });
        if (reaches ? outcome === "reached" : outcome !== "invalid_arguments") { this.args.set(tool.name, args); break; }
      }
    }
  }

  areaOf(state, tool) { return state.areas.find((a) => a.tools.includes(tool.name)).id; }

  /**
   * Calls the tools for one account and compares each with /api/state. Calls that may reach the provider run one by one, so each request
   * belongs to one call. With `together`, refused calls run at once and must cause no request at all; if one does, they are repeated one
   * by one to name it. `ref` is how the account is named, its alias unless given.
   */
  async sweep(account, label, { tools = this.tools, together = false, ref = account.alias } = {}) {
    const state = await this.state();
    const now = state.accounts.find((a) => a.sub === account.sub);
    const rows = tools.map((tool) => ({ tool, want: expected(state, now, tool, this.accountless) }));
    const serial = async (list) => {
      for (const row of list) {
        const { outcome, made } = await this.call(row.tool, ref);
        row.got = outcome;
        const others = mailboxes(made).filter((m) => m !== this.email(account.name));
        if (others.length) this.tally.equal(this.provider, account.name, row.tool.name, `${label}, other mailboxes contacted`, "", others.join(" "));
      }
    };
    if (!together) await serial(rows);
    else {
      // add_account and list_accounts touch no provider, so they belong with the refused calls.
      const reaching = (row) => row.want === "reached" || row.want === OPTIONAL;
      const refused = rows.filter((row) => !reaching(row));
      const before = this.fakes.requests.length;
      const results = await pool(refused, CONCURRENCY, (row) => this.rpc(row.tool.name, this.argsFor(row.tool, ref)));
      const made = this.fakes.requests.length - before;
      // The repeat alone would miss a request that only the first refusal makes.
      this.tally.equal(this.provider, account.name, "(refused calls)", `${label}, provider requests`, 0, made);
      if (made) await serial(refused);
      else refused.forEach((row, i) => { row.got = outcomeOf(results[i], 0, 0); });
      await serial(rows.filter(reaching));
    }
    for (const { tool, want, got } of rows) {
      // With Invites off, a change to an event may first read it to learn about guests, then refuse.
      const guests = want === "reached" && !now.groups.invite && this.takesGuests(tool) && /^invites(?: after|$)/.test(got);
      const met = guests || (want === OPTIONAL && (got === "reached" || got === "permission")) ? want : got;
      this.tally.equal(this.provider, account.name, tool.name, label, want, met);
      this.tally.count(this.provider, this.areaOf(state, tool), met !== want ? "mismatch" : guests ? "invites" : want === OPTIONAL ? got : want);
    }
    return rows;
  }

  /** The tools whose input takes account "all": the rest refuse it by name or as an argument. */
  async acceptingAll() {
    const found = [];
    for (const tool of this.tools.filter((t) => !this.accountless.has(t.name))) {
      const { text } = await this.rpc(tool.name, this.argsFor(tool, "all"));
      if (!/does not accept account "all"|^Invalid arguments|^Input validation error/.test(text)) found.push(tool);
    }
    return found;
  }

  /** account "all", in each tool that takes it and in find_person, must contact exactly the accounts whose switches and consents allow it. */
  async everyone(pair, label, tools) {
    const state = await this.state();
    const rows = pair.map((account) => ({ account, now: state.accounts.find((a) => a.sub === account.sub) }));
    const listing = state.tools.find((t) => t.name === "list_accounts");
    const check = async (name, called, args, want) => {
      const wants = rows.map(({ now }) => want(now));
      const contacted = mailboxes((await this.call({ name: called }, "all", args)).made);
      for (const [i, { account }] of rows.entries()) {
        if (wants[i] === OPTIONAL) continue;
        this.tally.equal(this.provider, account.name, name, `${label}, account=all, mailbox contacted`, wants[i] === "reached", contacted.includes(this.email(account.name)));
      }
    };
    for (const tool of tools) await check(tool.name, tool.name, this.argsFor(tool, "all"), (now) => expected(state, now, tool, this.accountless));
    for (const [area, name] of Object.entries(PERSON_TOOLS)) {
      const tool = this.tools.find((t) => t.name === name);
      const args = { name: "sample", email: "person@example.test", area, account: "all" };
      await check(`find_person(${area})`, "find_person", args, (now) => (toolOn(now, listing) ? expected(state, now, tool, this.accountless) : "off"));
    }
  }

  takesGuests(tool) {
    const def = this.listed.get(tool.name);
    return !!def.inputSchema.properties?.attendees || (!!def.inputSchema.properties?.event_id && !def.annotations?.readOnlyHint);
  }

  /**
   * The Invites switch, for each tool whose input takes guests: off, naming a guest is refused with nothing written to the provider and
   * naming none still runs; on, naming a guest runs.
   */
  async invites(account) {
    const tools = this.tools.filter((t) => t.providers.includes(this.provider) && this.listed.get(t.name).inputSchema.properties?.attendees);
    this.tally.equal(this.provider, account.name, "(invites)", "some tool takes guests", true, tools.length > 0);
    // A change reads the stored event while Invites is off, so it needs one that exists and has no guests.
    const create = tools.find((t) => !this.listed.get(t.name).inputSchema.properties.event_id);
    const { text } = await this.call(create, account.alias);
    const event_id = /"id":\s*"([^"]+)"/.exec(text)?.[1];
    this.tally.equal(this.provider, account.name, create.name, "Invites on, an event with no guest made", true, !!event_id);
    for (const on of [false, true]) {
      await this.switch(account, { group: "invite" }, on);
      for (const tool of tools) {
        const { attendees, ...found } = this.argsFor(tool, account.alias);
        // A title, so that a change still has a field once the guests are taken out.
        const alone = { ...found, title: "sample", ...(this.listed.get(tool.name).inputSchema.properties.event_id ? { event_id } : {}) };
        const check = async (label, args, want, writes) => {
          const { outcome, text, made } = await this.call(tool, account.alias, args);
          const got = text.includes(ZOHO_NO_GUEST_CHANGE) && !made.length ? "no guest changes" : outcome.replace(/ after \d+ provider requests$/, "");
          this.tally.equal(this.provider, account.name, tool.name, `Invites ${on ? "on" : "off"}, ${label}`, want, got);
          this.tally.equal(this.provider, account.name, tool.name, `Invites ${on ? "on" : "off"}, ${label}, writes to the provider`, writes, made.some((r) => !r.token && !["GET", "HEAD"].includes(r.method)));
        };
        const zohoChange = this.provider === "zoho" && tool.name === "update_event";
        const guest = { ...alone, attendees: ["guest@example.test"] };
        if (!on) {
          await check("with a guest", guest, "invites", false);
          // Zoho needs the switch for every change to an event.
          await check("no guest", alone, zohoChange ? "invites" : "reached", !zohoChange);
        } else await check("with a guest", guest, zohoChange ? "no guest changes" : "reached", !zohoChange);
      }
    }
  }

  /** postie_status must say for each tool of the areas what the switches and consents say, and contact no provider. */
  async status(account, label, areaIds) {
    const state = await this.state();
    const now = state.accounts.find((a) => a.sub === account.sub);
    const visible = toolOn(now, state.tools.find((t) => t.name === "list_accounts"));
    const words = { reached: "ready", off: "off", permission: "permission", unsupported: "unavailable" };
    for (const id of areaIds) {
      const before = this.fakes.requests.length;
      const { isError, text } = await this.rpc("postie_status", { area: id, account: now.alias });
      this.tally.equal(this.provider, account.name, "postie_status", `${label}, area ${id}, provider requests`, 0, this.fakes.requests.length - before);
      this.tally.equal(this.provider, account.name, "postie_status", `${label}, area ${id}, answered`, false, isError);
      if (isError) continue;
      const entry = JSON.parse(text).areas[0].accounts.find((a) => a.account === now.alias);
      this.tally.equal(this.provider, account.name, "postie_status", `${label}, area ${id}, account shown`, visible, !!entry);
      if (!visible || !entry) continue;
      const area = state.areas.find((a) => a.id === id);
      for (const tool of this.tools.filter((t) => area.tools.includes(t.name) && !this.accountless.has(t.name))) {
        const want = expected(state, now, tool, this.accountless);
        const got = entry.tools?.[tool.name];
        const either = want === OPTIONAL && (got === "ready" || got === "permission");
        this.tally.equal(this.provider, account.name, `postie_status(${tool.name})`, label, either ? got : words[want] ?? want, got);
      }
    }
  }

  /** find_person has no switch of its own: each of its reads must run or be refused exactly as the tool behind it. */
  async person(account, label, areaIds = Object.keys(PERSON_TOOLS)) {
    const state = await this.state();
    const now = state.accounts.find((a) => a.sub === account.sub);
    const visible = toolOn(now, state.tools.find((t) => t.name === "list_accounts"));
    for (const id of areaIds) {
      const tool = this.tools.find((t) => t.name === PERSON_TOOLS[id]);
      const want = visible ? expected(state, now, tool, this.accountless) : "off";
      const before = this.fakes.requests.length;
      const { isError, text } = await this.rpc("find_person", { name: "sample", email: "person@example.test", area: id, account: now.alias });
      const made = this.fakes.requests.slice(before);
      const coverage = isError ? [] : JSON.parse(text).coverage.filter((c) => c.area === tool.name);
      const ran = made.some((r) => !r.token) && coverage.some((c) => !c.state.startsWith("unavailable"));
      // An account hidden from lookup is left out altogether, so it has no coverage line.
      const refused = !made.length && (visible ? coverage.some((c) => c.state.startsWith("unavailable")) : !coverage.length);
      const got = isError ? `error (${text.slice(0, 160)})` : ran ? "reached" : refused ? "refused" : `neither (${made.length} requests, coverage ${JSON.stringify(coverage)})`;
      const met = want === OPTIONAL && (ran || refused) ? want : refused && want !== "reached" ? want : got;
      this.tally.equal(this.provider, account.name, `find_person(${id})`, label, want, met);
    }
  }
}

// ---- The five proofs

/** Link, unlink, relink, two accounts of one provider, and the switches a new link starts with. */
async function lifecycle(h) {
  const { provider, tally } = h;
  const check = (account, tool, label, want, got) => tally.equal(provider, account, tool, label, want, got);
  await h.unlinkAll();

  // Discovery needs a linked account, so it comes first and is undone.
  const first = await h.link("A");
  await h.allGroupsOn(first);
  await h.discover(first);
  await h.unlink(first);

  const empty = await h.state();
  const probe = empty.tools.find((t) => t.group === "read" && t.providers.includes(provider) && !h.accountless.has(t.name));
  const listing = empty.tools.find((t) => t.group === "read" && h.accountless.has(t.name));
  const listed = async () => {
    const { text } = await h.rpc(listing.name, {});
    return JSON.parse(text).accounts.map((a) => a.email).sort().join(" ");
  };
  check("none", listing.name, "no account linked", "", await listed());
  const accountTools = h.tools.filter((t) => !h.accountless.has(t.name));
  // A name rather than "default", which some tools that post refuse as an argument.
  for (const tool of accountTools) check("none", tool.name, "no account linked, account=nobody", "no_account", (await h.call(tool, "nobody")).outcome);
  for (const ref of ["default", "all"]) check("none", probe.name, `no account linked, account=${ref}`, "no_account", (await h.call(probe, ref)).outcome);
  const statusAccounts = async () => {
    const { text } = await h.rpc("postie_status", {});
    return JSON.parse(text).providers.flatMap((p) => p.accounts).sort().join(" ");
  };
  const person = async (ref) => {
    const before = h.fakes.requests.length;
    const { text } = await h.rpc("find_person", { name: "sample", email: "person@example.test", account: ref });
    return { text, made: h.fakes.requests.slice(before) };
  };
  check("none", "postie_status", "no account linked", "", await statusAccounts());
  check("none", "find_person", "no account linked, requests", 0, (await person("all")).made.length);

  const a = await h.link("A");
  check("A", listing.name, "linked", h.email("A"), await listed());
  check("A", "postie_status", "linked", a.alias, await statusAccounts());
  await h.person(a, "fresh link");
  check("A", probe.name, "linked", "reached", (await h.call(probe, a.alias)).outcome);

  const groups = (await h.state()).groups;
  const offByDefault = (list) => list.filter((g) => !g.defaultOn).map((g) => g.id).sort().join(" ");
  const offNow = (account) => Object.entries(account.groups).filter(([id, on]) => !on && groups.some((g) => g.id === id)).map(([id]) => id).sort().join(" ");
  const defaults = async (account, label) => {
    const now = (await h.state()).accounts.find((x) => x.sub === account.sub);
    check(account.name, "(switches)", `${label}, groups off`, offByDefault(groups), offNow(now));
    check(account.name, "(switches)", `${label}, unticked tools`, "{}", JSON.stringify(now.tools));
    check(account.name, "(switches)", `${label}, safety groups that start on`, "", groups.filter((g) => MUST_START_OFF(g.id) && now.groups[g.id] !== false).map((g) => g.id).join(" "));
  };
  await defaults(a, "fresh link");
  for (const id of ["send", "settings", "invite", "share", "chat_send"]) check("A", "(switches)", `group ${id} is listed`, true, groups.some((g) => g.id === id));
  for (const kind of ["_replace", "_delete"]) check("A", "(switches)", `a ${kind} group is listed`, true, groups.some((g) => g.id.endsWith(kind)));
  await h.sweep(a, "fresh link", { tools: h.tools.filter((t) => t.providers.includes(provider) && groups.some((g) => g.id === t.group && !g.defaultOn)) });

  const b = await h.link("B");
  check("B", listing.name, "two linked", [h.email("A"), h.email("B")].sort().join(" "), await listed());
  const isDefault = async () => (await h.state()).accounts.find((x) => x.isDefault)?.email ?? "none";
  check("A", "(default)", "two linked", h.email("A"), await isDefault());
  const reaches = async (account, ref, label) => {
    const { outcome, made } = await h.call(probe, ref);
    check(account.name, probe.name, label, "reached", outcome);
    check(account.name, probe.name, `${label}, mailbox used`, h.email(account.name), mailboxes(made).join(" "));
  };
  await reaches(a, a.alias, "two linked");
  await reaches(b, b.alias, "two linked");
  await reaches(a, "default", "account=default");

  await h.switch(a, { group: probe.group }, false);
  check("A", probe.name, "its group off", "off", (await h.call(probe, a.alias)).outcome);
  await reaches(b, b.alias, "group off on A only");
  const other = (await h.state()).accounts.find((x) => x.sub === b.sub);
  check("B", "(switches)", "group off on A only", true, other.groups[probe.group]);
  await h.switch(a, { group: probe.group }, true);
  // Leave A far from the defaults, so a relink that kept anything would show.
  await h.allGroupsOn((await h.state()).accounts.find((x) => x.sub === a.sub));
  await h.switch(a, { tool: probe.name }, false);

  const { revoked } = await h.unlink(a);
  // Microsoft has no way to revoke one refresh token, see removeAccount.
  const revocable = provider !== "microsoft";
  check("A", "(revoke)", "unlinked", revocable, revoked);
  if (revocable) {
    const sent = provider === "google" ? h.fakes.fake.revoked : h.fakes.zohoFake.revoked;
    check("A", "(revoke)", "tokens revoked at the provider", `${provider === "google" ? "rt" : "zrt"}-${h.email("A")}`, [...new Set(sent.filter((t) => t.endsWith(h.email("A"))))].join(" "));
  } else console.log(`${provider} lifecycle: SKIPPED the check that the token was revoked at the provider, as Microsoft has no call for it`);
  const since = h.fakes.requests.length;
  check("B", listing.name, "A unlinked", h.email("B"), await listed());
  check("B", "(default)", "default A unlinked", h.email("B"), await isDefault());
  await reaches(b, b.alias, "A unlinked");
  await reaches(b, "default", "account=default after A unlinked");
  // The alias as a word of its own, so a sentence that names it counts and a longer alias that begins the same does not.
  const alias = new RegExp(`(^|[^\\w.-])${a.alias.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}($|[^\\w.-]|\\.(?!\\w))`);
  const namesA = (value) => (typeof value === "string" ? alias.test(value) || value.includes(h.email("A")) : !!value && typeof value === "object" && Object.values(value).some(namesA));
  const withoutA = (tool, text) => {
    let reply = text;
    try { reply = JSON.parse(text); } catch {}
    check("A", tool, "unlinked, reply for account=all names the unlinked account", false, namesA(reply));
  };
  for (const tool of accountTools) {
    for (const ref of [a.alias, h.email("A")]) {
      const { outcome } = await h.call(tool, ref);
      check("A", tool.name, `unlinked, account=${ref === a.alias ? "alias" : "address"}`, "no_account", outcome);
    }
    // Every one, as a tool that does not take "all" must not name the account in its refusal either.
    withoutA(tool.name, (await h.rpc(tool.name, h.argsFor(tool, "all"))).text);
  }
  check("A", "postie_status", "unlinked", b.alias, await statusAccounts());
  withoutA("postie_status", (await h.rpc("postie_status", { account: "all" })).text);
  withoutA("find_person", (await person("all")).text);
  check("A", "find_person", "unlinked, account=alias, requests", 0, (await person(a.alias)).made.length);
  check("A", "(requests)", "after unlink", 0, h.fakes.requests.slice(since).filter((r) => r.mailbox === h.email("A")).length);

  const again = await h.link("A");
  await defaults(again, "linked again");
  await reaches(again, again.alias, "linked again");
  check("B", "(default)", "A linked again", h.email("B"), await isDefault());
}

/** Consent combinations: no extra service, each alone, pairs, and all. */
async function areas(h) {
  await h.unlinkAll();
  const full = await h.link("A");
  await h.allGroupsOn(full);
  await h.discover(full);
  const s = h.services;
  const combos = [[], ...s.map((id) => [id]), s.slice(0, 2), [s[0], s.at(-1)], s];
  for (const services of combos) {
    await h.unlinkAll();
    const account = await h.link("A", services);
    await h.allGroupsOn(account);
    const label = `services=${services.length === s.length ? "all" : services.join("+") || "none"}`;
    const state = await h.state();
    const now = state.accounts[0];
    // Without this, a server that reported every area as needing permission would pass.
    for (const area of state.areas) {
      const access = now.areas.find((a) => a.id === area.id).state;
      if (!area.providers.includes(h.provider)) h.tally.equal(h.provider, "A", `(area ${area.id})`, label, "unavailable", access);
      else if (area.included || services.includes(area.id)) h.tally.equal(h.provider, "A", `(area ${area.id})`, label, "on", access);
    }
    const rows = await h.sweep(account, label);
    await h.person(account, label);
    if (services !== s) continue;
    // An area that dropped a provider from all its tools would otherwise pass as unsupported.
    for (const area of state.areas.filter((x) => x.providers.includes(h.provider))) {
      h.tally.equal(h.provider, "A", `(area ${area.id})`, "with every consent, some tool reaches the provider", true, rows.some((row) => row.got === "reached" && area.tools.includes(row.tool.name)));
    }
  }
  await extraConsents(h);
}

/**
 * One area with all its extra consents must run every tool it supports. Withholding one of them must then refuse at least one tool for
 * permission. Other areas are left out, as their consents can carry the same provider scope.
 */
async function extraConsents(h) {
  const state = await h.state();
  for (const area of state.areas) {
    const extras = extrasOf(state, h.provider, area.id);
    if (!extras.length) continue;
    const own = [area.id, ...extras.map((s) => s.id)].filter((id) => h.services.includes(id));
    const tools = h.tools.filter((t) => area.tools.includes(t.name));
    for (const without of [null, ...extras]) {
      await h.unlinkAll();
      const account = await h.link("A", own.filter((id) => id !== without?.id));
      await h.allGroupsOn(account);
      const label = without ? `area ${area.id} without ${without.id}` : `area ${area.id} with its extra consents`;
      const rows = await h.sweep(account, label, { tools });
      if (without) h.tally.equal(h.provider, "A", `(consent ${without.id})`, label, true, rows.some((row) => row.got === "permission"));
    }
  }
}

/** Every group and every tool off then on, one at a time, calling every tool after each switch off and the tools it covers after each on. */
async function switches(h) {
  await h.unlinkAll();
  const account = await h.link("A");
  await h.allGroupsOn(account);
  await h.discover(account);
  const state = await h.state();
  const changes = [...state.groups.map((g) => ({ group: g.id })), ...h.tools.map((t) => ({ tool: t.name }))];
  for (const [index, change] of changes.entries()) {
    const name = change.group ? `group ${change.group}` : `tool ${change.tool}`;
    for (const on of [false, true]) {
      await h.switch(account, change, on);
      const now = (await h.state()).accounts[0];
      h.tally.equal(h.provider, "A", "(switches)", `${name} set`, on, change.group ? now.groups[change.group] : now.tools[change.tool]);
      // The tools the change should affect are called first, so the very next call is one of them.
      const hit = (t) => (change.group ? t.group === change.group : t.name === change.tool);
      const label = `${name} ${on ? "on" : "off"}`;
      // The next switch off calls all the others in this same state, so only the last switch on needs to.
      const rest = on && index < changes.length - 1 ? [] : h.tools.filter((t) => !hit(t));
      await h.sweep(account, label, { tools: [...h.tools.filter(hit), ...rest], together: true });
      // list_accounts also decides whether an account is offered to status and person lookup.
      const touched = h.tools.filter(hit).map((t) => t.name);
      const hides = touched.includes("list_accounts");
      await h.status(account, label, state.areas.filter((a) => hides || a.tools.some((t) => touched.includes(t))).map((a) => a.id));
      const reads = Object.keys(PERSON_TOOLS).filter((id) => hides || touched.includes(PERSON_TOOLS[id]));
      if (reads.length) await h.person(account, label, reads);
    }
  }
  await h.invites(account);
}

/** Two accounts: the switches and consent of either one hold for account "all", by alias and by address, and leave the other alone. */
async function accounts(h) {
  await h.unlinkAll();
  const a = await h.link("A");
  await h.allGroupsOn(a);
  await h.discover(a);
  const b = await h.link("B");
  await h.allGroupsOn(b);
  const taking = await h.acceptingAll();
  h.tally.equal(h.provider, "A", "(account=all)", "some tool takes it", true, taking.length > 0);
  await h.everyone([a, b], "two linked", taking);
  // A is linked first, so it is the default. Some tools that post refuse "default" as an argument.
  const noDefault = new Set();
  for (const tool of h.tools.filter((t) => !h.accountless.has(t.name))) {
    if (/Name the sending account|^Invalid arguments|^Input validation error/.test((await h.rpc(tool.name, h.argsFor(tool, "default"))).text)) noDefault.add(tool.name);
  }
  const refs = (account) => [["alias", account.alias], ["address", h.email(account.name)], ...(account.name === "A" ? [["default", "default"]] : [])];
  const takes = (ref, tools) => (ref === "default" ? tools.filter((t) => !noDefault.has(t.name)) : tools);
  for (const account of [a, b]) {
    for (const [kind, ref] of refs(account)) await h.sweep(account, `two linked, by ${kind}`, { tools: takes(ref, taking), ref });
  }

  const { groups } = await h.state();
  const changes = [...groups.map((g) => ({ group: g.id })), ...taking.map((t) => ({ tool: t.name }))];
  for (const account of [a, b]) {
    for (const change of changes) {
      const tools = h.tools.filter((t) => (change.group ? t.group === change.group : t.name === change.tool));
      if (!tools.length) continue;
      const label = `${change.group ? `group ${change.group}` : `tool ${change.tool}`} off on ${account.name} only`;
      await h.switch(account, change, false);
      if (tools.some((t) => t.name === "list_accounts" || taking.includes(t))) await h.everyone([a, b], label, taking);
      for (const [kind, ref] of refs(account)) await h.sweep(account, `${label}, by ${kind}`, { tools: takes(ref, tools), ref, together: true });
      await h.switch(account, change, true);
    }
  }

  for (const name of ["A", "B"]) {
    await h.unlinkAll();
    const pair = [await h.link("A", name === "A" ? [] : h.services), await h.link("B", name === "B" ? [] : h.services)];
    for (const account of pair) await h.allGroupsOn(account);
    const label = `mail consent only on ${name}`;
    await h.everyone(pair, label, taking);
    const bare = pair.find((account) => account.name === name);
    for (const [kind, ref] of refs(bare)) await h.sweep(bare, `${label}, by ${kind}`, { tools: takes(ref, h.tools), ref, together: true });
  }
}

/** /mcp/{area} lists that area's tools and the listing tool, and the same gate applies there. */
async function connectors(h) {
  await h.unlinkAll();
  const account = await h.link("A");
  await h.allGroupsOn(account);
  await h.discover(account);
  const state = await h.state();
  const shared = h.tools.filter((t) => t.group === "read" && h.accountless.has(t.name)).map((t) => t.name);
  for (const area of state.areas) {
    h.path = `/${area.id}`;
    const names = (await h.client.listTools()).map((t) => t.name).sort();
    const want = [...new Set([...area.tools, ...shared])].sort();
    h.tally.equal(h.provider, "A", "(tools/list)", `/mcp/${area.id}`, want.join(" "), names.join(" "));
    const tools = h.tools.filter((t) => want.includes(t.name));
    await h.sweep(account, `/mcp/${area.id}`, { tools });
    const own = [...new Set(tools.filter((t) => area.tools.includes(t.name)).map((t) => t.group))];
    for (const group of own) await h.switch(account, { group }, false);
    await h.sweep(account, `/mcp/${area.id}, its groups off`, { tools });
    for (const group of own) await h.switch(account, { group }, true);
    const outside = h.tools.find((t) => !want.includes(t.name));
    const { outcome, made } = await h.call(outside, account.alias);
    h.tally.equal(h.provider, "A", outside.name, `/mcp/${area.id}, another area's tool`, "refused, 0 requests", `${outcome === "reached" || outcome === "ok" ? "answered" : "refused"}, ${made.length} requests`);
  }
  // The connectors must refuse for missing consent too.
  await h.unlinkAll();
  const bare = await h.link("A", []);
  await h.allGroupsOn(bare);
  for (const area of state.areas) {
    h.path = `/${area.id}`;
    await h.sweep(bare, `/mcp/${area.id}, mail consent only`, { tools: h.tools.filter((t) => area.tools.includes(t.name)) });
  }
  h.path = "";
}

const RUN = { lifecycle, areas, switches, accounts, connectors };

function table(tally) {
  const columns = ["reached", "ok", "off", "permission", "unsupported", "invites", "mismatch"];
  const rows = new Map();
  for (const [key, count] of tally.cells) {
    const [provider, area, outcome] = key.split(" ");
    const row = rows.get(`${provider} ${area}`) ?? {};
    row[outcome] = count;
    rows.set(`${provider} ${area}`, row);
  }
  const line = (label, values) => `${label.padEnd(20)}${values.map((v) => String(v).padStart(12)).join("")}`;
  return [line("provider area", columns), ...[...rows].sort(([a], [b]) => a.localeCompare(b)).map(([label, row]) => line(label, columns.map((c) => row[c] ?? 0)))].join("\n");
}

/** One provider's sections, in a thread of its own. */
async function runProvider({ provider, sections, built, verbose }) {
  const tally = new Tally();
  const h = new Harness(provider, built, tally, verbose);
  try {
    await h.start();
    for (const section of sections) {
      const from = Date.now(), before = tally.checks;
      await RUN[section](h);
      console.log(`${provider} ${section}: ${tally.checks - before} checks, ${((Date.now() - from) / 1000).toFixed(1)} s`);
    }
  } catch (error) {
    tally.mismatches.push(`${provider}/-/-/run: expected a complete run got ${error.message}`);
    if (verbose) console.error(error.stack);
  } finally {
    await h.server?.stop();
  }
  return { ...tally };
}

/** A thread each, so that one provider's fakes do not wait on another's: allowed calls run one at a time. */
function inThread(job) {
  return new Promise((done, fail) => {
    const worker = new Worker(new URL(import.meta.url), { workerData: { matrix: job } });
    worker.once("message", (tally) => { done(tally); worker.terminate(); });
    worker.once("error", fail);
    worker.once("exit", (code) => fail(new Error(`the ${job.provider} thread stopped with code ${code}`)));
  });
}

export async function local({ providers, sections, verbose = false, report }) {
  const started = Date.now();
  const tally = new Tally();
  const built = await buildLocal("matrix");
  try {
    for (const part of await Promise.all(providers.map((provider) => inThread({ provider, sections, built, verbose })))) {
      tally.checks += part.checks;
      Object.assign(tally.byProvider, part.byProvider);
      tally.mismatches.push(...part.mismatches);
      for (const [key, count] of part.cells) tally.cells.set(key, count);
    }
  } finally {
    await rm(built.scratch, { recursive: true, force: true });
  }
  const accepted = KNOWN.flatMap(knownLines);
  const failed = tally.mismatches.filter((line) => !accepted.includes(line));
  const known = tally.mismatches.filter((line) => accepted.includes(line));
  // Only the areas proof makes these cases, so only a run of it can find one stale.
  if (sections.includes("areas")) {
    for (const line of accepted.filter((l) => providers.includes(l.split("/")[0]))) {
      const seen = known.filter((l) => l === line).length;
      if (seen !== 1) failed.push(`KNOWN case seen ${seen} times, pinned at 1: ${line}`);
    }
  }
  const seconds = (Date.now() - started) / 1000;
  console.log(`\n${table(tally)}\n`);
  for (const line of failed.slice(0, 200)) console.log(`MISMATCH ${line}`);
  if (failed.length > 200) console.log(`and ${failed.length - 200} more mismatches`);
  for (const k of KNOWN) console.log(`KNOWN ${known.filter((line) => knownLines(k).includes(line)).length} mismatches: ${k.reason}`);
  console.log(providers.map((p) => `${p} ${tally.byProvider[p] ?? 0}`).join(", "));
  console.log(`${tally.checks} checks, ${failed.length} mismatches, ${known.length} known, ${seconds.toFixed(1)} s`);
  if (report) {
    const cells = [...tally.cells].map(([key, count]) => { const [provider, area, outcome] = key.split(" "); return { provider, area, outcome, count }; });
    await writeReport(report, { schema: 1, providers, sections, checks: tally.checks, mismatches: failed.length, known: known.length, duration_ms: Math.round(seconds * 1000), cells });
  }
  return tally.checks && !failed.length ? 0 : 1;
}

async function writeReport(path, data) {
  await mkdir(dirname(path), { recursive: true });
  await writeFile(path, `${JSON.stringify(data, null, 2)}\n`);
}

// ---- Live: an owner's loopback server with real test accounts. Access is only ever reduced, then put back.

const LOOPBACK = new Set(["localhost", "127.0.0.1", "[::1]"]);

/**
 * An owner session cookie, sealed as src/session.ts seals it, from the key and first owner in the server's own settings file, and a seal
 * made with the same key, so that a switch record that was written or edited by hand is not accepted.
 */
async function ownerAccess(env) {
  const values = {};
  const text = await readFile(resolve(root, env.LIVE_OWNER_ENV_FILE || ".dev.vars"), "utf8").catch(() => { throw new Refusal("live_owner_env_file_unreadable"); });
  for (const line of text.split(/\r?\n/)) {
    const match = /^\s*(?:export\s+)?([A-Z_]+)\s*=\s*(.*?)\s*$/.exec(line);
    if (match) values[match[1]] = match[2].replace(/^(["'])(.*)\1$/, "$2");
  }
  const email = String(values.OWNER_EMAILS ?? "").split(",")[0].trim().toLowerCase();
  if (!email || !values.TOKEN_KEY) throw new Refusal("live_owner_settings_missing");
  const bundled = await build({ entryPoints: [join(root, "src/crypto.ts")], bundle: true, format: "esm", platform: "neutral", write: false, logLevel: "silent" });
  const { signValue, toB64Url } = await import(`data:text/javascript;base64,${Buffer.from(bundled.outputFiles[0].text).toString("base64")}`);
  const sign = (value) => signValue(values.TOKEN_KEY, toB64Url(new TextEncoder().encode(JSON.stringify(value))));
  return {
    cookie: `__Host-session=${await sign({ email, exp: Date.now() + 3_600_000, purpose: "session" })}`,
    seal: ({ origin, run, created, accounts, changes }) => sign({ purpose: "matrix-switches", origin, run, created, accounts, changes }),
  };
}

/** Replaces the record in one step. `changes` holds the switches this run turned off and has not yet turned on again. */
async function saveRecord(path, record, seal) {
  await writeFile(`${path}.tmp`, `${JSON.stringify({ ...record, seal: await seal(record) }, null, 2)}\n`, { mode: 0o600 });
  await rename(`${path}.tmp`, path);
}

/** The only two owner requests live mode makes: read the state, and set one switch. */
function ownerApi(origin, cookie) {
  const send = async (path, init) => {
    const response = await fetch(origin + path, { redirect: "manual", signal: AbortSignal.timeout(30_000), ...init, headers: { cookie, origin, ...init?.headers } });
    if (response.status !== 200) throw new LiveError(`owner_api_http_${response.status}`);
    return response.json();
  };
  return {
    state: () => send("/api/state"),
    set: (sub, change, on) => send(`/api/accounts/${encodeURIComponent(sub)}/switch`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ ...change, on }) }),
  };
}

/**
 * Turns on again only the groups the run itself turned off and left off, on accounts that are still allowed, naming each, then compares
 * the rest with the record and reports each difference without touching it. Returns those lines.
 */
async function restore(api, record, addresses) {
  const allowed = (account) => !!account && addresses.has(account.email.toLowerCase());
  let state = await api.state();
  const find = (sub) => state.accounts.find((a) => a.sub === sub);
  for (const { sub, group } of record.changes) {
    const account = find(sub);
    if (!allowed(account) || account.groups[group] !== false) continue;
    console.log(`Turning on group ${group} of account ${record.accounts.find((a) => a.sub === sub)?.number}`);
    await api.set(sub, { group }, true);
  }
  state = await api.state();
  record.changes = record.changes.filter(({ sub, group }) => find(sub)?.groups[group] !== true);
  const word = (on) => (on ? "on" : "off");
  return record.accounts.flatMap((saved) => {
    const account = find(saved.sub);
    if (!account) return [`account ${saved.number} is gone`];
    if (!allowed(account)) return [`account ${saved.number} is not in LIVE_ALLOWED_ADDRESSES: refused, nothing changed on it`];
    const differs = (kind, name, was, is) => (was === is ? [] : [`account ${saved.number} ${kind} ${name} is ${word(is)} and the record says ${word(was)}: refused, run ${record.run} has no pending change for it`]);
    return [
      ...Object.entries(saved.groups).flatMap(([id, on]) => differs("group", id, on, account.groups[id])),
      ...[...new Set([...Object.keys(saved.tools), ...Object.keys(account.tools)])].flatMap((t) => differs("tool", t, saved.tools[t] ?? true, account.tools[t] ?? true)),
    ];
  });
}

export async function live(env, { providers, report, restoreFile, forceOld = false }) {
  let host;
  try { host = new URL(String(env.LIVE_URL ?? "").trim()).hostname; } catch { throw new Refusal("live_url_invalid"); }
  if (!LOOPBACK.has(host)) throw new Refusal("live_url_not_loopback");
  const cfg = readConfig(env);
  const { cookie, seal } = await ownerAccess(env);
  const api = ownerApi(cfg.origin, cookie);
  if (restoreFile) {
    const record = JSON.parse(await readFile(restoreFile, "utf8"));
    if (record.origin !== cfg.origin) throw new Refusal("live_restore_file_other_server");
    if (!Array.isArray(record.changes) || record.seal !== await seal(record)) throw new Refusal("live_restore_file_altered");
    // The owner may have changed switches on purpose since an old run was killed.
    if (!forceOld && !(Date.now() - Date.parse(record.created) <= DAY_MS)) throw new Refusal("live_restore_file_old");
    const pending = record.changes.length;
    const left = await restore(api, record, cfg.addresses);
    await saveRecord(restoreFile, record, seal);
    for (const line of left) console.log(`NOT restored: ${line}`);
    console.log(`${pending - record.changes.length} switches turned on again, ${left.length} differences left`);
    return left.length ? 1 : 0;
  }

  const started = Date.now();
  const tally = new Tally();
  const client = new McpClient(cfg);
  await client.signIn();
  await client.initialize(cfg.expectVersion);
  const listed = new Map((await client.listTools()).map((t) => [t.name, t]));
  const state = await api.state();
  const { data } = await client.callTool("list_accounts", {}, true);
  if (data?.manage_url) checkManageUrl(data.manage_url, cfg.hosts, cfg.denied);
  const allowed = state.accounts
    .map((account, i) => ({ account, number: i + 1 }))
    .filter(({ account }) => cfg.addresses.has(account.email.toLowerCase()) && providers.includes(account.provider));
  if (!allowed.length) throw new Refusal("live_no_allowed_account");

  const record = { origin: cfg.origin, run: newRunId(), created: new Date().toISOString(), changes: [], accounts: allowed.map(({ account, number }) => ({ number, sub: account.sub, groups: account.groups, tools: account.tools })) };
  const recordFile = resolve(root, env.LIVE_STATE_FILE || `.wrangler/matrix-switches-${Date.now()}.json`);
  await mkdir(dirname(recordFile), { recursive: true });
  // Fails rather than overwrite a record that may still hold a change to undo.
  await writeFile(recordFile, "", { mode: 0o600, flag: "wx" });
  await saveRecord(recordFile, record, seal);
  console.log(`Switches recorded in ${recordFile}`);

  let stopped = false;
  const stop = () => { stopped = true; console.error("Stopping. Switches are being restored first."); };
  process.on("SIGINT", stop);
  process.on("SIGTERM", stop);
  let left = [], skipped = 0;
  try {
    for (const { account, number } of allowed) {
      const address = account.email.toLowerCase();
      const argsFor = (name) => inertArgs(name, listed.get(name).inputSchema, { alias: account.alias, address, prefix: "postie-live-matrix" });
      for (const group of state.groups.map((g) => g.id).filter((id) => account.groups[id])) {
        if (stopped) break;
        // The snapshot is as old as the run, and a group switched off since then must stay off.
        if ((await api.state()).accounts.find((a) => a.sub === account.sub)?.groups[group] !== true) {
          console.log(`SKIPPED account ${number} group ${group}: it is no longer on`);
          continue;
        }
        // Written before the switch moves, so a killed run can still be undone.
        record.changes = [{ sub: account.sub, group }];
        await saveRecord(recordFile, record, seal);
        try {
          await api.set(account.sub, { group }, false);
          const now = await api.state();
          const off = now.accounts.find((a) => a.sub === account.sub);
          const areaOf = (tool) => now.areas.find((a) => a.tools.includes(tool.name)).id;
          assert.equal(off.groups[group], false, "the switch did not turn off");
          for (const tool of now.tools.filter((t) => t.group === group && listed.get(t.name)?.inputSchema.properties?.account)) {
            if (stopped) break;
            const supported = tool.providers.includes(account.provider) && off.areas.find((a) => a.id === areaOf(tool)).state !== "unavailable";
            const want = off.status === "reauth_needed" ? "needs_relink" : supported ? "switched_off" : "unsupported";
            const reply = await client.callTool(tool.name, argsFor(tool.name), !!listed.get(tool.name).annotations?.readOnlyHint);
            tally.equal(account.provider, `account ${number}`, tool.name, `group ${group} off`, want, reply.ok ? "answered" : reply.cls);
            tally.count(account.provider, areaOf(tool), reply.ok || reply.cls !== want ? "mismatch" : want === "unsupported" ? want : "off");
          }
          // One read of another group still works. Only tools that need nothing but the account and a search or a window.
          const read = now.tools.find((t) => {
            const def = listed.get(t.name);
            return off.status === "ok" && t.group !== group && def?.annotations?.readOnlyHint && def.inputSchema.properties?.account &&
              (def.inputSchema.required ?? []).every((key) => ["account", "query", "start", "end"].includes(key)) &&
              expected(now, off, t, new Set()) === "reached";
          });
          if (read) {
            const reply = await client.callTool(read.name, argsFor(read.name), true);
            tally.equal(account.provider, `account ${number}`, read.name, `group ${group} off`, "answered", reply.ok ? "answered" : reply.cls);
            tally.count(account.provider, areaOf(read), reply.ok ? "reached" : "mismatch");
          } else {
            skipped++;
            console.log(`SKIPPED account ${number} group ${group} off: no read tool of another group could be called, so "another group still works" is not checked`);
          }
        } finally {
          await api.set(account.sub, { group }, true);
          record.changes = [];
          await saveRecord(recordFile, record, seal);
        }
      }
    }
  } finally {
    left = await restore(api, record, cfg.addresses);
    await saveRecord(recordFile, record, seal);
    process.removeListener("SIGINT", stop);
    process.removeListener("SIGTERM", stop);
    for (const line of left) console.log(`NOT restored: ${line}. Run --live --restore ${recordFile}`);
  }

  const seconds = (Date.now() - started) / 1000;
  console.log(`\n${table(tally)}\n`);
  for (const line of tally.mismatches) console.log(`MISMATCH ${line}`);
  console.log(`${allowed.length} accounts, ${tally.checks} checks, ${tally.mismatches.length} mismatches, ${skipped} other-group checks skipped, switches ${left.length ? "NOT " : ""}restored, ${seconds.toFixed(1)} s`);
  if (report) {
    const cells = [...tally.cells].map(([key, count]) => { const [provider, area, outcome] = key.split(" "); return { provider, area, outcome, count }; });
    await writeReport(report, { schema: 1, live: true, checks: tally.checks, mismatches: tally.mismatches.length, skipped, restored: !left.length, duration_ms: Math.round(seconds * 1000), cells });
  }
  return tally.checks && !tally.mismatches.length && !left.length && !stopped ? 0 : 1;
}

async function main(env, argv) {
  const { values } = parseArgs({ args: argv, options: { provider: { type: "string" }, only: { type: "string" }, report: { type: "string" }, live: { type: "boolean" }, restore: { type: "string" }, "force-old": { type: "boolean" }, verbose: { type: "boolean" } } });
  if (values.provider && !PROVIDERS.includes(values.provider)) throw new Refusal("unknown_provider");
  if (values.only && !SECTIONS.includes(values.only)) throw new Refusal("unknown_section");
  if ((values.restore && !values.live) || (values.only && values.live) || (values["force-old"] && !values.restore)) throw new Refusal("bad_arguments");
  const providers = values.provider ? [values.provider] : PROVIDERS;
  // Paths are the caller's, and building the Worker changes directory.
  const report = values.report && resolve(values.report);
  if (values.live) return live(env, { providers, report, restoreFile: values.restore && resolve(values.restore), forceOld: values["force-old"] });
  return local({ providers, sections: values.only ? [values.only] : SECTIONS, verbose: values.verbose, report });
}

if (!isMainThread && workerData?.matrix) {
  parentPort.postMessage(await runProvider(workerData.matrix));
} else if (isMainThread && process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  main(process.env, process.argv.slice(2)).then((code) => { process.exitCode = code; }, (error) => {
    console.error(error instanceof Refusal ? `Refused to start: ${error.cls}` : `Failed: ${error instanceof LiveError ? error.cls : error.message}`);
    process.exitCode = error instanceof Refusal ? 3 : 1;
  });
}
