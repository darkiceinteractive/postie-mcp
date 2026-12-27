#!/usr/bin/env node
// Upgrade and rollback rehearsal. Runs a released version of the real Worker on loopback with fake providers, links accounts and MCP clients
// through the real pages, then starts this version on the same Durable Object and KV files, goes back, and comes forward again.
//   node test/live/upgrade.mjs [old source folder or git ref, v0.2.2 if left out] [--only main,key,...] [--verbose]
// Every request the Worker makes is answered in this process, so nothing can reach a real provider. See docs/live-tests.md.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash, createHmac, randomBytes } from "node:crypto";
import { cp, mkdir, readdir, readFile, rm, stat } from "node:fs/promises";
import { join, resolve } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { parseArgs } from "node:util";
import { inertArgs } from "./lib.mjs";
import { approve, buildLocal, bundleWorker, createWorker, Jar, loadFakes, OWNER, root, setSwitch, target } from "./local-server.mjs";

const SECTIONS = ["main", "key", "areas", "interrupted", "zoho", "setup"];
const { values: options, positionals: [from = "v0.2.2", ...extra] } = parseArgs({ allowPositionals: true, options: { only: { type: "string" }, verbose: { type: "boolean" } } });
const only = options.only?.split(",") ?? SECTIONS;
if (extra.length || !only.every((s) => SECTIONS.includes(s))) {
  console.error(`Usage: node test/live/upgrade.mjs [old source folder or git ref] [--only ${SECTIONS.join(",")}] [--verbose]`);
  process.exit(3);
}

/** Faults inside 0.2.2 itself, which show after going back to it and which nothing here can mend. Each must still be seen, so the list stays true. */
const NO_ZOHO = "0.2.2 takes any account that is not Microsoft for a Google one";
const KNOWN = {
  "rollback: the refusal for a Zoho account does not send the owner to Google": NO_ZOHO,
  "rollback: Check on a Zoho account does not send its token to Google": NO_ZOHO,
  "rollback webhooks: a calendar receiver is told that it gets nothing more": "0.2.2 reads mail cursors only and skips a calendar webhook every round",
  "rollback clients: one on an area address still works": "0.2.2 has no area addresses",
  "second upgrade: a Zoho account checked on the old version works without help": "Check on 0.2.2 marked it as signed out. Check on this version brings it back",
  "default is Zoho: removing it does not send its token to Google": NO_ZOHO,
  "default is Zoho: removing it leaves no access token behind": "0.2.2 does not know the table of Zoho access tokens",
  "setup page: a webhook survives going back": "0.2.2 looks for the owner in the settings only, not in what the setup page saved",
};

const began = Date.now(), results = [], s = JSON.stringify;
const enter = (name) => console.log(`\n== ${name}`);
const note = (text) => console.log(`  note   ${text}`);
/** Records one expectation. A failed one never stops the run, since later checks may show how far the fault reaches. */
function check(id, ok, detail) {
  const known = KNOWN[id], outcome = ok ? (known ? "FIXED?" : "ok") : known ? "known" : "FAIL";
  results.push({ id, outcome });
  if (outcome !== "ok" || options.verbose) console.log(`  ${outcome.padEnd(6)} ${id}${ok ? "" : `: ${known ?? String(s(detail)).slice(0, 600)}`}`);
}
const same = (id, got, want) => check(id, s(got) === s(want), { got, want });

// ---- Both versions, built with the same packages

const OLD = "old", NEW = "new";
for (const signal of ["SIGINT", "SIGTERM"]) process.once(signal, () => process.exit(130));
const built = await buildLocal("upgrade"), { scratch } = built;
const fakes = built.fakes = await loadFakes(scratch), { fake, msFake, zohoFake } = fakes;
let oldTree = resolve(root, from);
if (!await stat(oldTree).then((found) => found.isDirectory(), () => false)) {
  oldTree = join(scratch, "old-source");
  await mkdir(oldTree);
  try {
    execFileSync("tar", ["-x", "-C", oldTree], { input: execFileSync("git", ["-C", root, "archive", "--format=tar", from], { maxBuffer: 1 << 28 }) });
  } catch {
    await rm(scratch, { recursive: true, force: true });
    console.error(`${from} is neither a folder nor a git ref here. A copy without tags needs: git fetch --tags`);
    process.exit(3);
  }
}
await bundleWorker(oldTree, join(scratch, "old.js"));
const readJson = async (...path) => JSON.parse(await readFile(join(...path), "utf8"));
const versions = { [OLD]: (await readJson(oldTree, "package.json")).version, [NEW]: (await readJson(root, "package.json")).version };
const settings = { [OLD]: { config: await readJson(oldTree, "wrangler.jsonc"), scriptPath: join(scratch, "old.js") }, [NEW]: { config: built.config, scriptPath: join(scratch, "worker.js") } };

// ---- Providers and webhook receivers. Stricter than the shared fakes: a provider refuses a token it did not issue, as the real ones do.

const PROVIDER_OF = { "oauth.test": "google", "mslogin.test": "microsoft", "zohoaccounts.test": "zoho" };
const PREFIX = { google: "rt-", microsoft: "msrt-", zoho: "zrt-" };
/** Refresh tokens sent to a provider that did not issue them. */
const strayTokens = [];
/** Microsoft refresh tokens replaced by a newer one. Entra lets these live on for a while; refusing them shows the new one was saved. */
const retired = new Set();
const hooks = new Map();

function hook(name) {
  const h = { url: `https://hook.test/${name}`, secret: `whsec_${randomBytes(32).toString("base64")}`, up: true, got: [], refused: 0, unsigned: 0 };
  hooks.set(`/${name}`, h);
  return h;
}
async function receive(request) {
  const h = hooks.get(new URL(request.url).pathname), text = await request.text(), body = JSON.parse(text), header = (name) => request.headers.get(`webhook-${name}`);
  if (!h.up) { h.refused++; return new Response(null, { status: 503 }); }
  const want = createHmac("sha256", Buffer.from(h.secret.slice(6), "base64")).update(`${header("id")}.${header("timestamp")}.${text}`).digest("base64");
  if (!header("signature").split(" ").includes(`v1,${want}`)) h.unsigned++;
  if (body.type === "verification") return Response.json({ challenge: body.challenge });
  h.got.push(body);
  return new Response(null, { status: 204 });
}
async function answer(request) {
  const url = new URL(request.url), provider = PROVIDER_OF[url.hostname];
  if (url.hostname === "hook.test") return receive(request);
  if (!provider || request.method !== "POST") return fakes.respond(request);
  const form = new URLSearchParams(await request.clone().text()), sent = form.get("refresh_token") ?? form.get("token") ?? url.searchParams.get("token");
  const stray = sent && !sent.startsWith(PREFIX[provider]);
  if (stray) strayTokens.push(`${sent.split("-")[0]} sent to ${provider} ${url.pathname}`);
  if (stray || retired.has(sent)) return Response.json({ error: "invalid_grant" }, { status: 400 });
  const reply = await fakes.respond(request);
  if (!sent || !reply.ok || !url.pathname.endsWith("/token")) return reply;
  const grant = await reply.clone().json();
  if (grant.refresh_token && grant.refresh_token !== sent) retired.add(sent);
  return reply;
}

// ---- One Worker at a time, on one port, since client tokens are bound to the address

let port = 0, origin, running;
/** Starts one version on a state folder. Stopping kills the process, as a crash would. */
async function start(version, state, bindings = {}) {
  assert.ok(!running, "a server is still running");
  const log = (message) => { if (options.verbose) console.log(`  worker ${message}`); };
  running = createWorker({ ...built, config: settings[version].config }, {
    log, answer, port, scriptPath: settings[version].scriptPath, resourcePersistencePath: state, handleStructuredLogs: ({ message }) => log(String(message)),
    bindings: { MICROSOFT_CLIENT_ID: undefined, MICROSOFT_CLIENT_SECRET: undefined, ...bindings },
  });
  ({ origin, port } = await running.ready);
  port = Number(port);
  const hubs = await running.getDurableObjectNamespace("HUB"), hub = hubs.get(hubs.idFromName("hub"));
  return {
    subscriptions: () => hub.listEventSubscriptions(),
    /** What the once-a-minute alarm runs, without waiting for it. */
    rounds: async (count) => { for (let i = 0; i < count; i++) await hub.runEvents(); },
    stop: async () => { const mf = running; running = undefined; await mf.dispose(); },
  };
}
/** Opens a SQLite file of a stopped server: the Hub's own, or the list of alarms beside it. */
async function database(state, use, file = "hub") {
  const dir = join(state, "do/postie-Hub"), name = (await readdir(dir)).find((f) => f.endsWith(".sqlite") && (f === "metadata.sqlite") === (file === "alarms"));
  const db = new DatabaseSync(join(dir, name));
  try { return use(db); } finally { db.close(); }
}

// ---- The owner's browser

const signIn = async (jar) => {
  fake.codes.owner = { sub: "owner", email: OWNER, scope: "openid email" };
  await jar.go(`/login/callback?${new URLSearchParams({ code: "owner", state: target(await jar.go("/login")).searchParams.get("state") })}`);
};
const getState = async (jar) => (await jar.go("/api/state")).json();
const post = (jar, path, body) => jar.go(path, { method: "POST", headers: { origin, "content-type": "application/json" }, body: s(body) });
const onAccount = (jar, { sub }, action, body) => post(jar, `/api/accounts/${encodeURIComponent(sub)}/${action}`, body);
const pressCheck = async (jar, account) => (await onAccount(jar, account, "check")).json();
const flip = async ({ sub }, ...changes) => { for (const change of changes) assert.equal((await setSwitch(owner, origin, sub, change)).status, 200); };

/** Opens the provider's consent page. `query` is what the accounts page adds, such as services=calendar&account=... */
const openLink = async (jar, provider, query = "") => target(await jar.go(`/${provider}/start${query && `?${query}`}`)).searchParams;
/** The provider sends the browser back. Google adds what this mailbox gave the same Google app before, here as `granted`. */
async function finishLink(jar, asked, { provider, email, granted = "" }) {
  const code = `link-${provider}-${email}`, scope = asked.get("scope") + granted, query = new URLSearchParams({ code, state: asked.get("state") });
  if (provider === "google") fake.codes[code] = { sub: `g-${email}`, email, scope, hd: "example.test", refresh: `rt-${email}` };
  else if (provider === "microsoft") msFake.codes[code] = { id: `ms-${email}`, email, scope, refresh: `msrt-${email}`, tid: "11111111-2222-3333-4444-555555555555" };
  else { zohoFake.codes[code] = { zuid: 7001, email, scope: scope.replace(/,/g, " ") }; query.set("location", "au"); }
  for (const token of retired) if (token.startsWith(`msrt-${email}`)) retired.delete(token);
  return target(await jar.go(`/${provider}/callback?${query}`)).searchParams;
}
async function link(jar, account, query) {
  const back = await finishLink(jar, await openLink(jar, account.provider, query), account);
  assert.ok(back.get("linked"), `${account.provider} ${account.email} was not linked: ${back}`);
  const found = (await getState(jar)).accounts.find((a) => a.provider === account.provider && a.email === account.email);
  account.sub = found.sub;
  return found;
}
const allow = ({ sub }, services) => `account=${encodeURIComponent(sub)}&services=${services}`;

// ---- MCP clients

const REDIRECT = "http://127.0.0.1:1/callback", VERIFIER = "v".repeat(64);
/** Registers a client and has the owner allow it. The code is exchanged by `redeem`, which may happen on another version. */
async function authorise(path) {
  const registered = await (await fetch(`${origin}/oauth/register`, { method: "POST", headers: { "content-type": "application/json" }, body: s({ client_name: "Rehearsal", redirect_uris: [REDIRECT], grant_types: ["authorization_code", "refresh_token"], response_types: ["code"], token_endpoint_auth_method: "none" }) })).json();
  const resource = path && { resource: origin + path }, code_challenge = createHash("sha256").update(VERIFIER).digest("base64url");
  const back = await approve(origin, `${origin}/authorize?${new URLSearchParams({ response_type: "code", client_id: registered.client_id, redirect_uri: REDIRECT, scope: "mcp", state: "s", ...resource, code_challenge, code_challenge_method: "S256" })}`);
  return { path: path ?? "/mcp", id: registered.client_id, resource, code: back.searchParams.get("code") };
}
async function token(client, form) {
  const response = await fetch(`${origin}/oauth/token`, { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ client_id: client.id, ...client.resource, ...form }).toString() });
  const grant = await response.json();
  if (!response.ok) return `${response.status} ${grant.error}`;
  Object.assign(client, { access: grant.access_token, refresh: grant.refresh_token ?? client.refresh });
  return "ok";
}
const redeem = (client) => token(client, { grant_type: "authorization_code", code: client.code, redirect_uri: REDIRECT, code_verifier: VERIFIER });
/** Renews the client's access token, as clients do every hour. */
const renew = (client) => token(client, { grant_type: "refresh_token", refresh_token: client.refresh });
const newClient = async (path) => { const client = await authorise(path); assert.equal(await redeem(client), "ok"); return client; };

const JSON_HEADERS = { "content-type": "application/json", accept: "application/json, text/event-stream" };
let ids = 0;
async function rpc(client, method, params = {}) {
  const id = ++ids;
  const response = await fetch(origin + client.path, { method: "POST", headers: { ...JSON_HEADERS, authorization: `Bearer ${client.access}`, "mcp-protocol-version": "2025-11-25" }, body: s({ jsonrpc: "2.0", id, method, params }) });
  const text = await response.text(), frames = text.split(/\r?\n\r?\n/).map((f) => f.split(/\r?\n/).filter((l) => l.startsWith("data:")).map((l) => l.slice(5)).join(""));
  for (const data of [text, ...frames]) { try { const reply = JSON.parse(data); if (reply.id === id) return reply; } catch { /* another frame, or plain text */ } }
  return { error: { message: `${response.status} ${text}` } };
}
const serverVersion = async (client) => {
  const { result, error } = await rpc(client, "initialize", { protocolVersion: "2025-11-25", capabilities: {}, clientInfo: { name: "rehearsal", version: "1" } });
  return result?.serverInfo?.version ?? error.message;
};
const listTools = async (client) => (await rpc(client, "tools/list")).result?.tools ?? [];

const REFUSALS = [["off", /switched off/], ["permission", /has not granted|needs_scopes/], ["relink", /reauth_needed/], ["unsupported", /is not available for|is unavailable/], ["invalid", /^Invalid arguments|Input validation error/]];
/** One tool call on its own, so the provider requests made meanwhile are its own. `outcome` is what the owner's settings did with it. */
async function call(client, name, args = {}) {
  const before = fakes.requests.length;
  const { result, error } = await rpc(client, "tools/call", { name, arguments: args });
  const text = result?.content?.[0]?.text ?? error.message, ok = !!result && !result.isError, reached = fakes.requests.slice(before).filter((r) => !r.token).length;
  const refusal = !ok && REFUSALS.find(([, words]) => words.test(text))?.[0];
  return { ok, text, reached, data: ok ? JSON.parse(text) : undefined, outcome: refusal ? (reached ? `${refusal} after ${reached} requests` : refusal) : reached ? "reached" : ok ? "ok" : !result || text === "Unexpected error" ? `broken: ${text}` : "handler" };
}
/** True when the switches and permissions let the call through, whatever the provider or the tool itself then said. */
const allowed = (outcome) => ["reached", "ok", "handler"].includes(outcome);
const search = (client, account) => call(client, "search", { account, query: "in:inbox" });

/** Calls each tool for each account with arguments that name nothing real, and returns "alias tool" to outcome. */
async function probe(client, tools, accounts) {
  const seen = {};
  for (const tool of tools) {
    const schema = tool.inputSchema, props = schema.properties ?? {};
    for (const { alias, email } of props.account ? accounts : [{ alias: "-", email: "nobody@example.test" }]) {
      const args = inertArgs(tool.name, schema, { alias, address: email, prefix: "postie-live-20200101000000abcdef" });
      if (!props.account) delete args.account;
      seen[`${alias} ${tool.name}`] = (await call(client, tool.name, args)).outcome;
    }
  }
  return seen;
}
/** Compares two probes: nothing refused before may run now, and nothing that ran may be refused. */
const compareProbes = (id, before, after) =>
  same(`${id}: every call still runs or is still refused`, Object.keys(before).filter((k) => k in after && allowed(before[k]) !== allowed(after[k])).map((k) => `${k}: ${before[k]} to ${after[k]}`), []);
const omit = (seen, alias) => Object.fromEntries(Object.entries(seen).filter(([k]) => !k.startsWith(`${alias} `)));

// ---- Mail events

const events = (client, method, params) => rpc(client, `events/${method}`, params);
const poll = (client, account, cursor, more) => events(client, "poll", { name: "email.received", arguments: { account }, ...(cursor && { cursor }), ...more });
/** Asks until the server says there is no more. */
async function drain(client, account, cursor) {
  const subjects = [];
  for (let i = 0, truncated = false; ; i++) {
    const { result, error } = await poll(client, account, cursor);
    subjects.push(...(result ? result.events.map((e) => e.data.subject) : [`error: ${error.message}`]));
    cursor = result?.cursor ?? cursor;
    truncated ||= !!result?.truncated;
    if (!result?.hasMore || i > 20) return { subjects: subjects.sort(), cursor, truncated };
  }
}
const checkTool = async (client, cursor, max_results = 25) => {
  const { data } = await call(client, "check_new_mail", { account: "all", ...(cursor && { cursor }), max_results });
  return { subjects: data.messages.map((m) => /^Subject: (.*)$/m.exec(m.headers)[1]), cursor: data.cursor, more: data.has_more };
};
/** A cursor as it would be had the client last asked `hours` earlier: every position moves back, the ids seen since stay. Clocks cannot be moved here. */
function aged(cursor, hours) {
  const c = JSON.parse(Buffer.from(cursor, "base64url"));
  for (const p of Object.values(c.a)) for (const key of ["w", "f", "l"]) if (p[key]) p[key] -= hours * 3_600_000;
  return Buffer.from(s(c)).toString("base64url");
}
const subscribe = async (client, h, account, more) => {
  const { result, error } = await events(client, "subscribe", { name: "email.received", arguments: { account }, delivery: { mode: "webhook", url: h.url, secret: h.secret }, ...more });
  return result ? "ok" : error.message;
};
const subjectsAt = (h) => h.got.filter((b) => b.eventId && b.data?.subject).map((b) => b.data.subject).sort();
const isTold = (h) => h.got.some((b) => b.type === "terminated");

let mails = 0;
/** New mail in an inbox. */
function arrive({ provider, email }, subject, at = Date.now()) {
  const id = `mail${++mails}`, message = { id, from: "sender@outside.test", to: email, subject, body: subject, date: new Date(at).toISOString() };
  if (provider === "google") (fake.mailboxes[email] ??= []).push([fakes.gmailMessage({ ...message, threadId: `t-${id}`, messageId: `<${id}@outside.test>`, date: new Date(at).toUTCString() })]);
  else if (provider === "microsoft") (msFake.mailboxes[email] ??= []).push(fakes.msMessage({ ...message, conv: `c-${id}` }));
  else zohoFake.mailboxes[email].messages.push(fakes.zohoMessage({ ...message, id: String(8_000_000_000_000 + mails) }));
}

// ---- What the owner and the clients see

async function look(jar, client) {
  const found = await call(client, "search", { account: "all", query: "in:inbox newer_than:30d", max_results: 5 });
  return {
    accounts: Object.fromEntries((await getState(jar)).accounts.map((a) => [a.sub, { alias: a.alias, email: a.email, provider: a.provider, isDefault: a.isDefault, status: a.status, scopes: [...a.scopes].sort(), groups: a.groups, tools: a.tools }])),
    listed: ((await call(client, "list_accounts")).data?.accounts ?? []).map((a) => `${a.alias} ${a.provider} ${a.status} ${a.isDefault}`).sort(),
    search: Object.fromEntries((found.data?.results ?? []).map((r) => [r.account, r.threads.map((t) => t.subject).sort()])),
  };
}
/** Compares the accounts of two looks. `changes` says by alias what should differ. Switches that only the newer version knows are left out. */
function compareAccounts(id, before, after, changes = {}) {
  for (const [sub, was] of Object.entries(before.accounts)) {
    const now = after.accounts[sub], want = { ...was, ...changes[was.alias] };
    const groups = Object.keys(want.groups).filter((g) => now && g in now.groups && now.groups[g] !== want.groups[g]);
    const other = Object.keys(want).filter((key) => key !== "groups" && s(now?.[key]) !== s(want[key]));
    same(`${id}: ${was.alias} keeps its name, permissions, status and switches`, [...groups, ...other].map((key) => `${key}: ${s(want[key] ?? want.groups[key])} to ${s(now?.[key] ?? now?.groups[key])}`), []);
  }
}
/** The field names of a few answers, which a client may rely on. */
async function shapes(client) {
  const out = [];
  for (const [name, args, pick] of [["search", { account: "work", query: "in:inbox" }, (d) => d.threads[0]], ["search", { account: "shared-ms", query: "in:inbox" }, (d) => d.threads[0]], ["list_accounts", {}, (d) => d.accounts[0]], ["list_labels", { account: "Shared.G_1" }, (d) => d]]) {
    out.push(...Object.keys(pick((await call(client, name, args)).data)).map((key) => `${args.account ?? "-"} ${name}.${key}`));
  }
  return out.sort();
}
/** Odd but valid requests a client may send, to see whether one is newly refused. */
async function wire(client) {
  const out = [];
  for (const headers of [{ "content-type": "application/json; charset=utf-8" }, { accept: "*/*" }, { origin: "https://client.example.test" }, { "mcp-protocol-version": "2025-06-18" }]) {
    const response = await fetch(origin + client.path, { method: "POST", headers: { ...JSON_HEADERS, authorization: `Bearer ${client.access}`, ...headers }, body: s({ jsonrpc: "2.0", id: 1, method: "tools/list" }) });
    await response.body?.cancel();
    out.push(`${Object.values(headers)} ${response.status}`);
  }
  return out;
}

// ---- The installation every section starts from

const box = (provider, name, more) => ({ provider, email: `${name}@example.test`, ...more });
const A = {
  work: box("google", "work"), sharedG: box("google", "shared"), sharedM: box("microsoft", "shared"), team: box("microsoft", "team"), gone: box("google", "gone"), late: box("microsoft", "late"),
  flight: box("microsoft", "flight"), extra: box("google", "extra"), zoho: box("zoho", "zoho"),
  preview: box("google", "preview", { granted: " https://www.googleapis.com/auth/calendar.readonly https://www.googleapis.com/auth/calendar.events" }),
};
const owner = new Jar(), base = join(scratch, "state-base"), was = {};

async function install() {
  enter(`${versions.old}: a used installation`);
  const server = await start(OLD, base);
  owner.origin = origin;
  await signIn(owner);
  assert.equal((await post(owner, "/api/microsoft", { clientId: fakes.MS_CLIENT_ID, clientSecret: fakes.MS_CLIENT_SECRET })).status, 200);
  for (const a of [A.work, A.sharedG, A.sharedM]) arrive(a, `old mail for ${a.provider}`, Date.now() - 3_600_000);
  for (const a of [A.work, A.sharedG, A.sharedM, A.team, A.gone, A.late, A.preview]) await link(owner, a, a === A.work ? "settings=1" : "");
  for (const [a, alias] of [[A.sharedG, "Shared.G_1"], [A.sharedM, "shared-ms"]]) assert.equal((await onAccount(owner, a, "alias", { alias })).status, 200);
  await flip(A.work, { group: "organise", on: false }, { group: "send", on: true }, { group: "settings", on: true }, { tool: "get_attachment", on: false });
  await flip(A.sharedG, { tool: "forward_draft", on: false });
  await flip(A.sharedM, { group: "draft", on: false }, { group: "send", on: true }, { tool: "archive", on: false });
  await flip(A.team, { group: "read", on: false }, { group: "accounts", on: false });

  // The second one never names the address it wants, as some clients do.
  const desktop = await newClient("/mcp"), web = await newClient();
  same("the old version answers", await serverVersion(desktop), versions.old);
  fake.invalidGrant.add(`rt-${A.gone.email}`);
  was.pollAll = (await poll(desktop, "all")).result.cursor;
  was.pollWork = (await poll(desktop, "work")).result.cursor;
  const checking = (await checkTool(desktop)).cursor;
  const h = was.h = { down: hook("down"), named: hook("named"), namedDown: hook("named-down"), renewed: hook("renewed"), all: hook("all") };
  for (const [key, account] of [["down", "all"], ["named", "work"], ["namedDown", "work"], ["renewed", "Shared.G_1"], ["all", "all"]]) assert.equal(await subscribe(desktop, h[key], account), "ok");
  arrive(A.work, "one"); arrive(A.sharedG, "two"); arrive(A.sharedM, "three");
  const first = (await poll(desktop, "all", was.pollAll, { maxEvents: 1 })).result;
  Object.assign(was, { pollAll: first.cursor, polled: first.events.map((e) => e.data.subject) });
  was.checked = await checkTool(desktop, checking, 1);
  same("a poll and check_new_mail both stop part way", [was.polled.length, first.hasMore, was.checked.subjects.length, was.checked.more], [1, true, 1, true]);
  was.pollWork = (await drain(desktop, "work", was.pollWork)).cursor;
  h.down.up = h.namedDown.up = false;
  await server.rounds(3);
  same("webhooks report the same", [subjectsAt(h.all), subjectsAt(h.named), subjectsAt(h.renewed)], [["one", "three", "two"], ["one"], ["two"]]);
  check("webhooks: a receiver that is down leaves a queue", h.down.refused > 0 && h.namedDown.refused > 0, [h.down.refused, h.namedDown.refused]);

  was.drafts = {};
  for (const account of ["work", "Shared.G_1", "team"]) was.drafts[account] = (await call(desktop, "create_draft", { account, to: ["reader@example.test"], subject: `draft in ${account}`, body: "before the upgrade" })).data.draft_id;
  Object.assign(was, { tools: await listTools(desktop), shapes: await shapes(desktop), look: await look(owner, desktop), wire: await wire(desktop) });
  was.probe = await probe(desktop, was.tools, Object.values(was.look.accounts));
  same("the baseline has no odd answers", Object.entries(was.probe).filter(([, o]) => /broken|invalid|after/.test(o)), []);
  was.clients = { desktop, web };
  // Left half done when the server stops.
  was.flightAsked = await openLink(owner, "microsoft");
  was.flightClient = await authorise("/mcp");
  await server.stop();
}
/** A copy of the installation as the old version left it, with the clients and providers of that moment. */
async function copyOfBase(name) {
  msFake.rotate = false;
  for (const kept of [retired, msFake.invalidGrant, fake.invalidGrant]) kept.clear();
  fake.invalidGrant.add(`rt-${A.gone.email}`);
  strayTokens.length = 0;
  for (const h of hooks.values()) Object.assign(h, { up: true, got: [], refused: 0 });
  const state = join(scratch, `state-${name}`);
  await cp(base, state, { recursive: true });
  return { state, desktop: { ...was.clients.desktop }, web: { ...was.clients.web } };
}

const run = {};

run.main = async () => {
  const { state: live, desktop, web } = await copyOfBase("live"), h = was.h;
  h.namedDown.up = false;
  arrive(A.work, "five"); arrive(A.sharedM, "six"); arrive(A.team, "seven"); arrive(A.sharedG, "between");
  msFake.invalidGrant.add(`msrt-${A.late.email}`);
  msFake.rotate = true;
  const ALL = ["between", "five", "one", "six", "three", "two"], EARLIER = ["old mail for google", "old mail for google", "old mail for microsoft"];

  enter(`Upgrade to ${versions.new} on the same storage`);
  let server = await start(NEW, live);
  same("the owner is still signed in", (await owner.go("/api/state")).status, 200);
  same("clients: tokens from the old version still open /mcp", [await serverVersion(desktop), await serverVersion(web)], [versions.new, versions.new]);
  // Before the first look for mail, as a daily renewal may come first.
  same("webhooks: one on one account can be renewed", await subscribe(desktop, h.renewed, "Shared.G_1"), "ok");
  let now = await look(owner, desktop);
  compareAccounts("accounts", was.look, now, { late: { status: "reauth_needed" } });
  same("accounts: list_accounts gives the same", now.listed, was.look.listed.map((l) => l.replace("late microsoft ok", "late microsoft reauth_needed")));
  const plus = (alias, subject) => ({ [alias]: [...was.look.search[alias], subject].sort() });
  same("search finds the old mail and what arrived meanwhile", now.search, { ...was.look.search, late: undefined, ...plus("work", "five"), ...plus("shared-ms", "six"), ...plus("Shared.G_1", "between") });

  const tools = await listTools(desktop), oldNames = new Set(was.tools.map((t) => t.name)), isOld = ([k]) => oldNames.has(k.split(" ")[1]);
  same("a client that remembers the old tool list can still call every tool", was.tools.flatMap((t) => {
    const next = tools.find((n) => n.name === t.name)?.inputSchema, needed = t.inputSchema.required ?? [];
    return next ? [...Object.keys(t.inputSchema.properties ?? {}).filter((k) => !next.properties?.[k]), ...(next.required ?? []).filter((k) => !needed.includes(k))].map((k) => `${t.name}.${k}`) : [t.name];
  }), []);
  const fields = await shapes(desktop);
  same("no field of an answer is gone", was.shapes.filter((f) => !fields.includes(f)), []);
  const probed = await probe(desktop, tools, Object.values(now.accounts));
  compareProbes("switches", omit(was.probe, "late"), omit(probed, "late"));
  same("an account whose access ended meanwhile asks for a new sign-in", probed["late search"], "relink");
  same("no refusal contacts a provider first", Object.entries(probed).filter(([, o]) => /after|broken|invalid/.test(o)), []);
  const { areas } = await getState(owner), areaOf = (tool) => areas.find((a) => a.tools.includes(tool))?.id;
  same("new areas: only an account whose Google grant already covered the calendar can use it", [...new Set(Object.entries(probed).filter(([k, o]) => !isOld([k]) && allowed(o)).map(([k]) => k.split(" ")).filter(([, tool]) => areaOf(tool)).map(([alias, tool]) => `${alias} ${areaOf(tool)}`))], ["preview calendar"]);

  const rest = ALL.filter((x) => !was.polled.includes(x));
  let all = await drain(desktop, "all", was.pollAll);
  same("polling: an old cursor gives each message once, none old and none missed", all.subjects, rest);
  const slept = await drain(desktop, "all", aged(was.pollAll, 3));
  same("polling: after three hours down, mail from one hour ago is not missed", [slept.subjects, slept.truncated], [[...EARLIER, ...rest].sort(), false]);
  same("polling: one account", (await drain(desktop, "work", was.pollWork)).subjects, ["five"]);
  same("polling: check_new_mail carries on", [...was.checked.subjects, ...(await checkTool(desktop, was.checked.cursor)).subjects].sort(), ALL);
  await flip(A.team, { group: "read", on: true });
  all = await drain(desktop, "all", all.cursor);
  same("polling: mail of an account that was off is caught up when it comes back", all.subjects, ["seven"]);
  await flip(A.team, { group: "read", on: false });

  await server.rounds(6);
  same("webhooks: those on every account and on one account carry on, renewed or not, with each new message once", [subjectsAt(h.all), subjectsAt(h.named), subjectsAt(h.renewed)], [["between", "five", "six"], ["five"], ["between"]]);
  same("webhooks: none has ended", [(await server.subscriptions()).length, [...hooks.values()].filter(isTold).length], [5, 0]);
  h.namedDown.up = true;
  same("webhooks: one that stopped while its receiver was down can be renewed", await subscribe(desktop, h.namedDown, "work"), "ok");
  await server.rounds(2);
  for (const [key, account, want] of [["down", "all", ALL], ["namedDown", "work", ["five", "one"]]]) {
    const gap = h[key].got.find((b) => b.type === "gap"), recovered = gap && await drain(desktop, account, gap.cursor);
    same(`webhooks: a queue from before becomes a notice whose cursor recovers all mail (${account})`, want.filter((x) => !recovered?.subjects.includes(x)), []);
    same("webhooks: unsubscribing works", !!(await events(desktop, "unsubscribe", { name: "email.received", arguments: { account }, delivery: { url: h[key].url } })).result, true);
  }

  const drafts = [(await call(desktop, "update_draft", { account: "work", draft_id: was.drafts.work, to: ["reader@example.test"], subject: "edited", body: "after" })).outcome];
  for (const [account, draft_id] of Object.entries(was.drafts)) drafts.push((await call(desktop, "send_draft", { account, draft_id })).outcome);
  same("drafts: one made before can be edited, and sent only where Send was on", drafts, ["reached", "reached", "off", "off"]);
  same("clients: renewal works", [await renew(desktop), await renew(web), await serverVersion(desktop), await serverVersion(web)], ["ok", "ok", versions.new, versions.new]);
  same("clients: a sign-in begun before the upgrade finishes after it", [await redeem(was.flightClient), await serverVersion(was.flightClient)], ["ok", versions.new]);
  same("linking: a consent begun before the upgrade finishes after it", (await finishLink(owner, was.flightAsked, A.flight)).get("linked"), "flight");
  same("clients: no kind of request is newly refused", await wire(desktop), was.wire);
  await server.stop();

  enter("The planned check, then a new area");
  arrive(A.work, "eight");
  // Brings the check forward that was planned for a minute later. The time is kept in two places, in nanoseconds.
  const due = BigInt(Date.now()) * 1_000_000n;
  same("webhooks: the next check is still planned", [
    await database(live, (db) => db.prepare("UPDATE _cf_METADATA SET value = ? WHERE key = 1").run(due).changes),
    await database(live, (db) => db.prepare("UPDATE _cf_ALARM SET scheduled_time = ?").run(due).changes, "alarms"),
  ], [1, 1]);
  server = await start(NEW, live);
  await serverVersion(desktop);
  for (let i = 0; i < 80 && !subjectsAt(h.all).includes("eight"); i++) await new Promise((r) => setTimeout(r, 100));
  same("webhooks: that check runs by itself on the new version", subjectsAt(h.all).includes("eight"), true);

  const before = await look(owner, desktop);
  fake.calendars[A.work.email] = [{ id: A.work.email, summary: "Calendar", primary: true, accessRole: "owner", timeZone: "UTC", events: [] }];
  for (const a of [A.work, A.sharedM]) await link(owner, a, allow(a, "calendar"));
  await flip(A.work, { group: "calendar_edit", on: false });
  await flip(A.sharedM, { tool: "list_events", on: false });
  fake.invalidGrant.delete(`rt-${A.gone.email}`);
  await link(owner, A.gone);
  now = await look(owner, desktop);
  same("new area: it adds permissions and drops none", [A.work, A.sharedM].flatMap((a) => before.accounts[a.sub].scopes.filter((x) => !now.accounts[a.sub].scopes.includes(x))), []);
  same("a revoked account signed in again keeps its name and switches", { ...now.accounts[A.gone.sub], scopes: 0 }, { ...before.accounts[A.gone.sub], status: "ok", scopes: 0 });

  await link(owner, A.zoho);
  assert.equal((await onAccount(owner, A.zoho, "alias", { alias: "zed" })).status, 200);
  Object.assign(h, { zoho: hook("zoho"), calendar: hook("calendar"), newNamed: hook("new-named"), oldNamed: hook("old-named") });
  const window = { start: new Date().toISOString(), end: new Date(Date.now() + 2 * 86_400_000).toISOString() };
  same("webhooks: new ones are taken", [await subscribe(desktop, h.calendar, "", { name: "calendar.changed", arguments: { account: "work", calendar_id: A.work.email, ...window } }), await subscribe(desktop, h.zoho, "zed"), await subscribe(desktop, h.newNamed, "Shared.G_1")], ["ok", "ok", "ok"]);
  const calendarClient = await newClient("/mcp/calendar");
  await server.rounds(5);
  all = await drain(desktop, "all", all.cursor);
  same("polling: only the message since", all.subjects, ["eight"]);
  const ahead = { look: await look(owner, desktop), cursor: all.cursor };
  ahead.probe = await probe(desktop, was.tools, Object.values(ahead.look.accounts));
  same("nothing was sent to the wrong provider, or signed with another secret", [strayTokens, [...hooks.values()].filter((x) => x.unsigned).length], [[], 0]);
  check("tokens: Microsoft handed out a new refresh token at each start, and it was saved", retired.size >= 2, retired.size);
  await server.stop();
  for (const x of hooks.values()) x.got = [];

  enter(`Roll back to ${versions.old} on what ${versions.new} wrote`);
  arrive(A.work, "nine"); arrive(A.sharedM, "ten"); arrive(A.zoho, "eleven");
  fake.calendars[A.work.email][0].events.push({ id: "ev1", summary: "Dentist", start: { dateTime: new Date(Date.now() + 3_600_000).toISOString() }, end: { dateTime: new Date(Date.now() + 7_200_000).toISOString() } });
  server = await start(OLD, live);
  same("rollback: the owner is still signed in", (await owner.go("/api/state")).status, 200);
  same("rollback: clients are still signed in and can renew", [await serverVersion(desktop), await serverVersion(web), await renew(desktop), await renew(web)], [versions.old, versions.old, "ok", "ok"]);
  now = await look(owner, desktop);
  compareAccounts("rollback", ahead.look, now);
  const rolled = await probe(desktop, was.tools, Object.values(now.accounts));
  compareProbes("rollback switches", omit(ahead.probe, "zed"), omit(rolled, "zed"));
  same("rollback: no tool runs on the Zoho account", Object.entries(rolled).filter(([k, o]) => k.startsWith("zed ") && allowed(o)), []);
  check("rollback: the refusal for a Zoho account does not send the owner to Google", !/Google/.test((await search(desktop, "zed")).text));
  same("rollback: nothing was sent to the wrong provider by using tools", strayTokens, []);
  all = await drain(desktop, "all", all.cursor);
  same("rollback polling: a cursor from the newer version works", all.subjects, ["nine", "ten"]);
  same("rollback polling: the same after three hours", (await drain(desktop, "all", aged(ahead.cursor, 3))).subjects, [...EARLIER, "nine", "ten"].sort());
  await server.rounds(6);
  same("rollback webhooks: those on every account and on one account carry on", [subjectsAt(h.all), subjectsAt(h.named)], [["nine", "ten"], ["nine"]]);
  same("rollback webhooks: the calendar and Zoho receivers never get mail", [h.calendar.got.filter((b) => b.data), h.zoho.got.filter((b) => b.data)], [[], []]);
  check("rollback webhooks: a calendar receiver is told that it gets nothing more", isTold(h.calendar));
  check("rollback clients: one on an area address still works", await renew(calendarClient) === "ok" && await serverVersion(calendarClient) === versions.old);
  await pressCheck(owner, A.zoho);
  check("rollback: Check on a Zoho account does not send its token to Google", !strayTokens.length);
  // What an owner may change meanwhile.
  await flip(A.sharedG, { group: "draft", on: false });
  await flip(A.work, { tool: "star", on: false });
  await link(owner, A.extra);
  await link(owner, A.sharedM);
  same("rollback webhooks: a new one on one account is taken", await subscribe(desktop, h.oldNamed, "Shared.G_1"), "ok");
  now = await look(owner, desktop);
  const back = { look: now, probe: await probe(desktop, was.tools, Object.values(now.accounts)) };
  await server.stop();
  for (const x of hooks.values()) x.got = [];

  enter(`Upgrade to ${versions.new} again`);
  arrive(A.work, "twelve"); arrive(A.sharedG, "thirteen");
  await database(live, (db) => {
    const { cursor } = db.prepare("SELECT cursor FROM event_subs WHERE url = ?").get(h.all.url);
    db.prepare("UPDATE event_subs SET cursor = ?, next_cursor = NULL WHERE url = ?").run(aged(cursor, 3), h.all.url);
  });
  server = await start(NEW, live);
  now = await look(owner, desktop);
  compareAccounts("second upgrade", back.look, now);
  same("second upgrade: clients are still signed in", [await serverVersion(desktop), await renew(desktop), await renew(calendarClient), await serverVersion(calendarClient)], [versions.new, "ok", "ok", versions.new]);
  const forward = await probe(desktop, tools, Object.values(now.accounts));
  compareProbes("second upgrade switches", omit(back.probe, "zed"), Object.fromEntries(Object.entries(omit(forward, "zed")).filter(isOld)));
  same("second upgrade: the calendar needs no new consent and follows its switches", [forward["work list_events"], forward["work create_event"], forward["shared-ms list_events"]], ["reached", "off", "off"]);
  same("second upgrade: an account signed in again on the old version asks for the calendar again", forward["shared-ms list_calendars"], "permission");
  check("second upgrade: a Zoho account checked on the old version works without help", allowed(forward["zed search"]));
  same("second upgrade: Check brings it back without a new sign-in", [(await pressCheck(owner, A.zoho)).status, (await search(desktop, "zed")).ok], ["ok", true]);
  all = await drain(desktop, "all", all.cursor);
  same("second upgrade polling: also Zoho mail that arrived on the old version", all.subjects, ["eleven", "thirteen", "twelve"]);
  await server.rounds(8);
  same("second upgrade webhooks: every account, also after three hours down", subjectsAt(h.all), [...EARLIER, "eleven", "thirteen", "twelve"].sort());
  same("second upgrade webhooks: Zoho mail from the time between", subjectsAt(h.zoho), ["eleven"]);
  same("second upgrade webhooks: the calendar notice arrives", h.calendar.got.map((b) => b.name), ["calendar.changed"]);
  same("second upgrade webhooks: those on one account carry on, whichever version made them", ["named", "renewed", "newNamed", "oldNamed"].map((key) => subjectsAt(h[key])), [["twelve"], ["thirteen"], ["thirteen"], ["thirteen"]]);
  await server.stop();
};

run.key = async () => {
  enter("TOKEN_KEY missing or changed at the upgrade");
  const { state, desktop } = await copyOfBase("key");
  let server = await start(NEW, state, { TOKEN_KEY: undefined });
  const lost = await search(desktop, "work"), page = await owner.go("/login");
  check("missing key: a tool says what is wrong", /key|set ?up/i.test(lost.text), lost.text);
  same("missing key: the page names the missing secret", [page.status, (await page.text()).includes("TOKEN_KEY")], [503, true]);
  await server.rounds(2);
  same("missing key: no webhook is lost", (await server.subscriptions()).length, 5);
  await server.stop();
  server = await start(NEW, state);
  compareAccounts("key put back", was.look, await look(owner, desktop));
  await server.stop();

  server = await start(NEW, state, { TOKEN_KEY: randomBytes(32).toString("base64") });
  const jar = new Jar(origin);
  same("changed key: the old owner session is refused", (await owner.go("/api/state")).status, 401);
  await signIn(jar);
  same("changed key: the owner can sign in and sees every account", (await getState(jar)).accounts.length, Object.keys(was.look.accounts).length);
  const wrong = await search(desktop, "work"), button = await pressCheck(jar, A.work);
  check("changed key: a tool says what is wrong", /key|sign|link/i.test(wrong.text), wrong.text);
  check("changed key: Check says what is wrong", /key|sign|link/i.test(button.error ?? "") || button.status !== "ok", button);
  await server.rounds(2);
  same("changed key: no webhook is lost, and each says why it waits", (await server.subscriptions()).map((x) => /^Paused: .*TOKEN_KEY/.test(x.lastError)), Array(5).fill(true));
  same("changed key: one can be renewed", await subscribe(desktop, was.h.all, "all"), "ok");
  await link(jar, A.preview);
  same("changed key: an account linked again works", (await search(desktop, "preview")).ok, true);
  await server.stop();
  server = await start(NEW, state);
  same("first key put back: accounts not touched meanwhile work", [(await search(desktop, "work")).ok, (await search(desktop, "Shared.G_1")).ok], [true, true]);
  const stuck = await search(desktop, "preview");
  check("first key put back: the account linked under the other key says what to do", /key|sign|link/i.test(stuck.text), stuck.text);
  await server.stop();
};

run.areas = async () => {
  enter("POSTIE_AREAS without Mail");
  const { state, desktop } = await copyOfBase("areas"), h = was.h;
  let server = await start(NEW, state, { POSTIE_AREAS: "calendar,files" });
  same("without Mail: clients stay signed in", await serverVersion(desktop), versions.new);
  same("without Mail: no mail tool runs", Object.entries(await probe(desktop, was.tools, Object.values(was.look.accounts))).filter(([k, o]) => allowed(o) && k !== "- list_accounts"), []);
  note(`without Mail, a call to search answers "${(await search(desktop, "work")).text}"`);
  same("without Mail: a poll says that it is unavailable", !!(await poll(desktop, "all", was.pollAll)).error, true);
  arrive(A.work, "while mail was out");
  await server.rounds(2);
  same("without Mail: no mail goes to a webhook, and each says why it waits", [[...hooks.values()].flatMap((x) => x.got), (await server.subscriptions()).map((x) => /^Paused: Mail is not enabled/.test(x.lastError))], [[], Array(5).fill(true)]);
  await link(owner, A.work, allow(A.work, "calendar"));
  const extraAccount = await link(owner, A.extra, "services=calendar");
  await server.stop();
  server = await start(NEW, state);
  const now = await look(owner, desktop), { accounts } = await getState(owner), scopes = now.accounts[A.work.sub].scopes;
  same("Mail back: adding an area meanwhile kept the mail permissions", was.look.accounts[A.work.sub].scopes.filter((x) => !scopes.includes(x)), []);
  compareAccounts("Mail back", was.look, now, { work: { scopes } });
  compareProbes("Mail back switches", was.probe, await probe(desktop, was.tools, Object.values(was.look.accounts)));
  same("Mail back: an account linked meanwhile shows that Mail needs permission", accounts.find((a) => a.sub === extraAccount.sub).areas.find((a) => a.id === "mail").state, "needs_permission");
  await server.rounds(4);
  same("Mail back: the webhooks catch up", [h.all, h.named].map((x) => subjectsAt(x).includes("while mail was out")), [true, true]);
  await server.stop();

  const mail = await copyOfBase("mail");
  server = await start(NEW, mail.state, { POSTIE_AREAS: "mail" });
  compareAccounts("Mail alone, as the installer offers", was.look, await look(owner, mail.desktop));
  same("Mail alone: the old tools and two lookups are listed", (await listTools(mail.desktop)).map((t) => t.name).filter((n) => !was.tools.some((t) => t.name === n)).sort(), ["find_person", "postie_status"]);
  await server.stop();
};

run.interrupted = async () => {
  enter("Upgrade interrupted and started again");
  const ADDED = ["meta", "chat_eligible", "mail_binding", "client_id", "revoked", "stopped_at", "unchecked", "paused"], reached = [];
  for (const delay of [0, 1, 2, 4, 20]) {
    const { state, desktop } = await copyOfBase(`killed-${delay}`), first = await start(NEW, state);
    const asking = search(desktop, "all").catch(() => {});
    await new Promise((r) => setTimeout(r, delay));
    await first.stop();
    await asking;
    reached.push(await database(state, (db) => ["accounts", "event_subs"].flatMap((table) => db.prepare(`PRAGMA table_info(${table})`).all()).filter((c) => ADDED.includes(c.name)).length));
    const server = await start(NEW, state);
    compareAccounts(`killed after ${delay} ms`, was.look, await look(owner, desktop));
    await server.stop();
  }
  check("killed at any moment, the tables have all the new columns or none", reached.every((n) => n === 0 || n === ADDED.length), reached);
};

run.zoho = async () => {
  enter("Rollback with Zoho as the default account");
  const { state, desktop } = await copyOfBase("zoho");
  let server = await start(NEW, state);
  await link(owner, A.zoho);
  assert.equal((await onAccount(owner, A.zoho, "default")).status, 200);
  await server.stop();
  server = await start(OLD, state);
  const refused = await search(desktop, "default");
  same("default is Zoho: the call is refused, not sent to another mailbox", [refused.ok, refused.reached], [false, 0]);
  strayTokens.length = 0;
  await owner.go(`/api/accounts/${encodeURIComponent(A.zoho.sub)}`, { method: "DELETE", headers: { origin } });
  check("default is Zoho: removing it does not send its token to Google", !strayTokens.length);
  same("default is Zoho: another account becomes the default", (await getState(owner)).accounts.filter((a) => a.isDefault).length, 1);
  await server.stop();
  check("default is Zoho: removing it leaves no access token behind", await database(state, (db) => !db.prepare("SELECT sub FROM access_tokens WHERE sub NOT IN (SELECT sub FROM accounts)").all().length));
  server = await start(NEW, state);
  same("default is Zoho: it can be linked again", !!(await link(owner, A.zoho)).alias, true);
  await server.stop();
};

run.setup = async () => {
  enter("A server set up through its own page, with SETUP_CODE and no other secret");
  await copyOfBase("unused");
  const state = join(scratch, "state-setup"), jar = new Jar(origin), h = hook("setup"), clientId = fake.clientId;
  const env = { OWNER_EMAILS: undefined, TOKEN_KEY: undefined, GOOGLE_CLIENT_ID: undefined, GOOGLE_CLIENT_SECRET: undefined, SETUP_CODE: "rehearsal-setup-code" };
  fake.clientId = "123456-rehearsal.apps.googleusercontent.com";
  try {
    let server = await start(OLD, state, env);
    same("setup page: saved on the old version", (await post(jar, "/api/setup", { code: env.SETUP_CODE, ownerEmail: OWNER, clientId: fake.clientId, clientSecret: "test-client-secret" })).status, 200);
    await signIn(jar);
    await link(jar, A.sharedG);
    const client = await newClient("/mcp"), works = async () => (await search(client, "shared")).ok;
    await server.stop();
    server = await start(NEW, state, env);
    same("setup page: owner, client, mail and webhooks work after the upgrade", [(await jar.go("/api/state")).status, await works(), await renew(client), await subscribe(client, h, "shared")], [200, true, "ok", "ok"]);
    arrive(A.sharedG, "setup mail");
    await server.rounds(2);
    same("setup page: a webhook reports new mail", subjectsAt(h), ["setup mail"]);
    await server.stop();
    server = await start(OLD, state, env);
    same("setup page: mail works after going back", await works(), true);
    await server.rounds(1);
    check("setup page: a webhook survives going back", (await server.subscriptions()).length === 1);
    await server.stop();
  } finally {
    fake.clientId = clientId;
  }
};

let crashed;
try {
  fakes.reset();
  await install();
  for (const section of SECTIONS) if (only.includes(section)) await run[section]();
} catch (error) {
  crashed = error;
  console.log(`\nStopped: ${error.stack}`);
} finally {
  await running?.dispose();
  await rm(scratch, { recursive: true, force: true });
}

const count = (outcome) => results.filter((r) => r.outcome === outcome).length;
const unseen = crashed || options.only ? [] : Object.keys(KNOWN).filter((id) => !results.some((r) => r.id === id));
for (const id of unseen) console.log(`Known fault not checked: ${id}`);
console.log(`\n${versions.old} to ${versions.new} and back: ${count("ok")} checks as expected, ${count("known")} known faults of ${versions.old}, ${count("FAIL")} failures, ${count("FIXED?")} known faults not seen, ${Math.round((Date.now() - began) / 1000)} s`);
process.exitCode = crashed || count("FAIL") || count("FIXED?") || unseen.length ? 1 : 0;
