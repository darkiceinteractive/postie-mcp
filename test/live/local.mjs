#!/usr/bin/env node
// Proves the live runner without live accounts: starts the real Worker on loopback with fake providers, links accounts through the real
// sign-in and consent pages, signs the runner in with bootstrap.mjs, then runs run.mjs as a separate process, as a nightly job would.
// Every request the Worker makes is answered here, so nothing can reach a real provider.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm, stat } from "node:fs/promises";
import { createRequire } from "node:module";
import { join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { build } from "esbuild";

const root = fileURLToPath(new URL("../../", import.meta.url));
process.chdir(root);
// Miniflare is what `wrangler dev` runs on. Used directly because only it can hand every outgoing request to a function.
const { Miniflare, convertV4MiniflareOptions } = createRequire(createRequire(import.meta.url).resolve("wrangler/package.json"))("miniflare");
const OWNER = "owner@example.test";
const verbose = process.argv.includes("--verbose");

await mkdir(".wrangler", { recursive: true });
const scratch = resolve(await mkdtemp(".wrangler/live-local-"));
const config = JSON.parse(await readFile("wrangler.jsonc", "utf8"));

await build({ entryPoints: ["src/index.ts"], bundle: true, format: "esm", platform: "neutral", conditions: ["workerd", "worker", "browser"], mainFields: ["module", "main"], external: ["cloudflare:*", "node:*"], target: "es2022", outfile: join(scratch, "worker.js"), logLevel: "warning" });
await build({ entryPoints: ["test/live/local-fakes.ts"], bundle: true, format: "esm", platform: "node", packages: "external", outfile: join(scratch, "fakes.mjs"), logLevel: "warning" });
const fakes = await import(pathToFileURL(join(scratch, "fakes.mjs")).href);
const { fake, msFake, zohoFake } = fakes;

class Jar {
  cookies = new Map();
  constructor(origin) { this.origin = origin; }
  async go(path, init = {}) {
    const response = await fetch(this.origin + path, { redirect: "manual", ...init, headers: { ...init.headers, cookie: [...this.cookies].map(([k, v]) => `${k}=${v}`).join("; ") } });
    for (const line of response.headers.getSetCookie()) {
      const [pair] = line.split(";"), at = pair.indexOf("=");
      if (/max-age=0(?:;|$)/i.test(line)) this.cookies.delete(pair.slice(0, at)); else this.cookies.set(pair.slice(0, at), pair.slice(at + 1));
    }
    return response;
  }
}
const target = (response) => new URL(response.headers.get("location"), response.url);

/** One Worker with its own state and accounts. */
async function startServer(accounts, { allSwitches, allOff }) {
  fakes.reset();
  const mf = new Miniflare(convertV4MiniflareOptions({
    host: "127.0.0.1", port: 0, name: "postie", modules: true, scriptPath: join(scratch, "worker.js"),
    compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
    durableObjects: { HUB: { className: "Hub", useSQLite: true } }, kvNamespaces: ["OAUTH_KV"],
    serviceBindings: { ASSETS: () => new Response("Not found", { status: 404 }) },
    outboundService: async (request) => {
      const body = ["GET", "HEAD"].includes(request.method) ? undefined : await request.arrayBuffer();
      const reply = await fakes.respond(new Request(request.url, { method: request.method, headers: [...request.headers], body })).catch((error) => {
        console.error(`No fake answer: ${error.message}`);
        return new Response(null, { status: 500 });
      });
      return new Response([204, 302, 304].includes(reply.status) ? null : await reply.arrayBuffer(), { status: reply.status, headers: [...reply.headers] });
    },
    bindings: {
      OWNER_EMAILS: OWNER, TOKEN_KEY: Buffer.from(Array.from({ length: 32 }, (_, i) => i)).toString("base64"),
      GOOGLE_CLIENT_ID: fake.clientId, GOOGLE_CLIENT_SECRET: "test-client-secret",
      MICROSOFT_CLIENT_ID: fakes.MS_CLIENT_ID, MICROSOFT_CLIENT_SECRET: fakes.MS_CLIENT_SECRET, ZOHO_CLIENT_ID: fakes.ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET: fakes.ZOHO_CLIENT_SECRET,
      GMAIL_API_BASE: "https://gmail.test", GOOGLE_API_BASE: "https://gapi.test", GOOGLE_OAUTH_BASE: "https://oauth.test", GOOGLE_AUTH_URL: "https://accounts.test/auth",
      MICROSOFT_LOGIN_BASE: "https://mslogin.test", GRAPH_API_BASE: "https://graph.test", ZOHO_ACCOUNTS_BASE: "https://zohoaccounts.test", ZOHO_MAIL_BASE: "https://zohomail.test", CHAT_API_BASE: "https://chat.test",
    },
  }));
  const origin = (await mf.ready).origin;

  const jar = new Jar(origin);
  fake.codes.owner = { sub: "owner", email: OWNER, scope: "openid email" };
  await jar.go(`/login/callback?${new URLSearchParams({ code: "owner", state: target(await jar.go("/login")).searchParams.get("state") })}`);
  const state = async () => (await jar.go("/api/state")).json();
  const { services, groups, tools } = await state();
  for (const { provider, email, only } of accounts) {
    const ids = services.filter((s) => s.providers.includes(provider) && (!only || only.includes(s.id))).map((s) => s.id);
    const asked = target(await jar.go(`/${provider}/start?services=${ids.join(",")}`)).searchParams;
    const code = `link-${email}`, scope = asked.get("scope"), query = new URLSearchParams({ code, state: asked.get("state") });
    if (provider === "google") {
      fake.codes[code] = { sub: `g-${email}`, email, scope, hd: "example.test", refresh: `rt-${email}` };
      fake.calendars[email] = [{ id: email, summary: "Calendar", primary: true, accessRole: "owner", timeZone: "UTC", events: [] }];
    } else if (provider === "microsoft") msFake.codes[code] = { id: `ms-${email}`, email, scope, refresh: `msrt-${email}`, tid: "11111111-2222-3333-4444-555555555555" };
    else {
      zohoFake.codes[code] = { zuid: 7000 + accounts.findIndex((a) => a.email === email), email, scope: scope.replace(/,/g, " ") };
      query.set("location", "au");
      zohoFake.workdriveFiles[email] = [];
    }
    const linked = target(await jar.go(`/${provider}/callback?${query}`)).searchParams.get("linked") ?? "";
    assert.ok(linked, `${provider} account was not linked`);
  }
  const changes = allSwitches ? groups.map((g) => ({ group: g.id, on: true })) : allOff ? tools.filter((t) => t.name !== "list_accounts").map((t) => ({ tool: t.name, on: false })) : [];
  for (const account of (await state()).accounts) for (const change of changes) {
    const response = await jar.go(`/api/accounts/${encodeURIComponent(account.sub)}/switch`, { method: "POST", headers: { origin, "content-type": "application/json" }, body: JSON.stringify(change) });
    assert.equal(response.status, 200);
  }
  return { origin, stop: () => mf.dispose() };
}

/** Only what the child needs, so no setting of the person running this leaks in. */
const childEnv = (extra) => ({ PATH: process.env.PATH, ...extra });

function child(file, args, env, onLine = () => {}, onStart = () => {}) {
  const proc = spawn(process.execPath, [join(root, "test/live", file), ...args], { env: childEnv(env), stdio: ["ignore", "pipe", "pipe"] });
  onStart(proc);
  let out = "";
  const read = (data) => { out += data; onLine(out); };
  proc.stdout.on("data", read);
  proc.stderr.on("data", read);
  return new Promise((done, fail) => { proc.on("error", fail); proc.on("close", (code) => done({ code, out })); });
}

/** Plays the owner's browser for bootstrap.mjs: opens the printed address, allows access, signs in and follows the way back. */
async function bootstrap(origin, out) {
  let opened;
  const { code, out: text } = await child("bootstrap.mjs", ["--out", out], { LIVE_URL: origin, LIVE_ALLOWED_HOSTS: new URL(origin).host }, (so_far) => {
    const url = /^(http:\S+\/authorize\?\S+)\n/m.exec(so_far)?.[1];
    if (!url || opened) return;
    opened = (async () => {
      const jar = new Jar(origin), page = await (await jar.go(url.slice(origin.length))).text();
      const handle = /name="handle" value="([^"]+)"/.exec(page)[1];
      const google = target(await jar.go("/authorize", { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ handle, decision: "approve" }) }));
      const back = target(await jar.go(`/login/callback?${new URLSearchParams({ code: "owner", state: google.searchParams.get("state") })}`));
      await (await fetch(back)).text();
    })();
  });
  await opened;
  assert.equal(code, 0, text);
  const saved = JSON.parse(await readFile(out, "utf8"));
  assert.equal((await stat(out)).mode & 0o777, 0o600);
  assert.ok(!text.includes(saved.refresh_token), "bootstrap printed a token");
  return saved;
}

const google = { provider: "google", email: "google@example.test" }, microsoft = { provider: "microsoft", email: "microsoft@example.test" }, zoho = { provider: "zoho", email: "zoho@example.test" };
const version = JSON.parse(await readFile("package.json", "utf8")).version;
const OLD = "postie-live-20200101000000abcdef", FUTURE = "postie-live-20990101000000abcdef";

// What must pass with every switch on, by provider.
const EVERY = ["check_new_mail", "find_person", "mark_read", "modify_labels", "trash", "untrash", "get_document", "export_document", "export_workbook",
  "create_folder", "move_file", "search_files", "list_task_lists", "list_tasks", "update_task", "search_contacts", "list_contact_groups", "find_free_time",
  "get_chat_space", "list_chat_messages", "get_chat_message"];
const NEW_CHECKS = {
  server: ["list_accounts", "postie_status"],
  google: [...EVERY, "archive", "star", "append_document_text", "export_presentation", "create_task_list", "rename_task_list", "delete_task_list"],
  microsoft: [...EVERY, "archive", "star", "append_document_text", "export_presentation", "create_task_list", "rename_task_list", "delete_task_list"],
  zoho: [...EVERY, "star"],
};

const SCENARIOS = [
  {
    name: "every switch on, two Google accounts", accounts: [google, { provider: "google", email: "second@example.test" }, microsoft, zoho], allSwitches: true, exit: 0,
    env: { LIVE_ALLOW_SEND: "1", LIVE_CHAT_SPACE: "spaces/test", LIVE_EXPECT_VERSION: version },
    prepare() {
      fake.calendars[google.email][0].events.push(...[OLD, FUTURE, "Lunch"].map((summary, i) => {
        const day = new Date(Date.now() - 86_400_000).toISOString().slice(0, 10);
        return { id: `old${i}`, summary, start: { dateTime: `${day}T0${i + 1}:00:00Z` }, end: { dateTime: `${day}T0${i + 2}:00:00Z` } };
      }));
      const updated = "2020-01-01T00:00:00.000Z";
      fake.taskLists[google.email] = [{ id: "tl-default", title: "My Tasks", updated }, { id: "tl-old", title: `${OLD} list`, updated }];
    },
    check(report) {
      assert.deepEqual(report.sweep, { found: 2, removed: 2, left: 0 });
      assert.deepEqual(fake.taskLists[google.email].map((list) => list.title), ["My Tasks"]);
      const passed = (tool, provider) => report.results.some((r) => r.tool === tool && r.provider === provider && r.outcome === "pass");
      for (const [provider, tools] of Object.entries(NEW_CHECKS)) for (const tool of tools) assert.ok(passed(tool, provider), `${tool} did not pass for ${provider}`);
      assert.deepEqual(fake.calendars[google.email][0].events.map((e) => e.summary), [FUTURE, "Lunch"]);
      assert.deepEqual(report.manual_cleanup, []);
      assert.ok(report.results.some((r) => r.tool === "send_chat_message" && r.outcome === "pass"), "the chat message was not sent");
      for (const kind of ["copy_event", "copy_document_text", "copy_sheet_values"]) assert.equal(report.results.filter((r) => r.tool === kind && r.outcome === "pass").length, 6, kind);
    },
  },
  {
    name: "switches as installed", accounts: [google, microsoft, zoho], exit: 0, env: { LIVE_ALLOW_SEND: "1" },
    check(report) {
      const refused = new Set(report.results.filter((r) => r.outcome === "refused").map((r) => r.tool));
      for (const tool of ["send_draft", "write_range", "share_file", "delete_contact", "delete_task", "delete_task_list", "create_event", "send_chat_message", "create_filter"]) assert.ok(refused.has(tool), `${tool} was not checked`);
      // With Delete tasks off, a new list could not be removed again, so none is made.
      for (const tool of ["create_task_list", "rename_task_list"]) {
        const rows = report.results.filter((r) => r.tool === tool && r.provider !== "zoho");
        assert.ok(rows.length && rows.every((r) => r.outcome === "skipped" && r.error_class === "no_cleanup"), `${tool} was not skipped`);
      }
    },
  },
  {
    name: "a provider that ignores an event change", accounts: [microsoft], allSwitches: true, exit: 1, prepare() { fakes.faults.ignoreEventChanges = true; },
    check: (report) => assert.ok(report.results.some((r) => r.tool === "update_event" && r.outcome === "fail" && r.error_class === "wrong_result")),
  },
  {
    name: "every tool switched off one by one", accounts: [google, microsoft, zoho], allOff: true, exit: 0,
    check(report) {
      assert.ok(report.results.every((r) => ["refused", "unsupported"].includes(r.outcome) || ["connect", "list_accounts", "postie_status"].includes(r.tool) || (r.outcome === "skipped" && r.tool.startsWith("copy_"))), "a tool did more than refuse");
      assert.deepEqual(report.tools_not_exercised, ["add_account", "find_person"]);
    },
  },
  {
    name: "interrupted while an event exists", accounts: [google], allSwitches: true, exit: 1,
    started(proc) { fakes.faults.watch = (request) => { if (request.method === "POST" && request.url.endsWith("/events?sendUpdates=all")) proc.kill("SIGINT"); }; },
    check(report) {
      assert.ok(report.results.some((r) => r.error_class === "interrupted"));
      assert.ok(report.results.some((r) => r.tool === "delete_event" && r.outcome === "pass"));
      assert.ok(!report.results.some((r) => r.area === "files"));
    },
  },
  {
    name: "a mail-only account and one that must be linked again", accounts: [{ ...google, only: [] }, microsoft], exit: 2,
    prepare() { msFake.invalidGrant.add(`msrt-${microsoft.email}`); },
    check(report) {
      assert.ok(report.results.some((r) => r.provider === "google" && r.error_class === "needs_permission" && r.outcome === "blocked"));
      assert.ok(report.results.some((r) => r.provider === "microsoft" && r.error_class === "needs_relink" && r.outcome === "blocked"));
    },
  },
  {
    name: "an account that is not on the allow-list, twice with one fixed token", accounts: [google, zoho], envOnly: true, exit: 0, allowed: [google.email],
    prepare() { this.before = zohoFake.calls.length; },
    check(report) {
      assert.ok(report.results.some((r) => r.provider === "zoho" && r.error_class === "account_not_allowed"));
      assert.equal(zohoFake.calls.length, this.before, "an account that is not allowed was contacted");
    },
  },
];

let failed = 0;
try {
  for (const [i, s] of SCENARIOS.entries()) {
    const server = await startServer(s.accounts, s);
    try {
      const tokenFile = join(scratch, `token-${i}.json`), reportFile = join(scratch, `report-${i}.json`);
      const saved = await bootstrap(server.origin, tokenFile);
      s.prepare?.();
      const credentials = s.envOnly ? { LIVE_CLIENT_ID: saved.client_id, LIVE_REFRESH_TOKEN: saved.refresh_token } : { LIVE_TOKEN_FILE: tokenFile };
      const run = () => child("run.mjs", ["--report", reportFile], {
        LIVE_URL: server.origin, LIVE_ALLOWED_HOSTS: new URL(server.origin).host, ...credentials, LIVE_ALLOWED_ADDRESSES: (s.allowed ?? s.accounts.map((a) => a.email)).join(","),
        LIVE_DELAY_MS: "0", LIVE_ZOHO_DELAY_MS: "0", LIVE_POLL_MS: "20", ...s.env,
      }, undefined, (proc) => s.started?.(proc));
      // A job that cannot keep the new token must be able to use the first one again.
      if (s.envOnly) assert.equal((await run()).code, s.exit, "the first run with a fixed token failed");
      const { code, out } = await run();
      console.log(`\n== ${s.name}\n${out.trim()}`);
      const text = await readFile(reportFile, "utf8"), report = JSON.parse(text), next = JSON.parse(await readFile(tokenFile, "utf8"));
      if (verbose) console.log(report.results.map((r) => JSON.stringify(r)).join("\n"));
      assert.equal(code, s.exit, `expected exit code ${s.exit}, got ${code}`);
      if (!s.envOnly) assert.notEqual(next.refresh_token, saved.refresh_token, "the new refresh token was not saved");
      for (const secret of [saved.refresh_token, next.refresh_token, ...s.accounts.map((a) => a.email), "example.test"]) assert.ok(!text.includes(secret) && !out.includes(secret), "the output holds a token or an address");
      assert.deepEqual(fakes.remaining(`postie-live-${report.run_id}`), [], "items were left behind");
      s.check?.(report);
      console.log("-- as expected");
    } catch (error) {
      failed++;
      console.log(`-- NOT as expected: ${error.message}`);
    } finally {
      await server.stop();
    }
  }
} finally {
  await rm(scratch, { recursive: true, force: true });
}
console.log(`\n${SCENARIOS.length - failed} of ${SCENARIOS.length} local scenarios as expected`);
process.exitCode = failed ? 1 : 0;
