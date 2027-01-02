import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { mkdtempSync, mkdirSync, writeFileSync, rmSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import { listClients, checkConnectorUrl, realDetect } from "../lib/clients.mjs";
import { ValidationError } from "../lib/validate.mjs";
import { call, makeRunner, fakeDetect, WORKER_URL } from "./support.mjs";

const MCP = `${WORKER_URL}/mcp`;
const CLI_IDS = ["claude", "codex", "gemini", "grok", "qwen", "agy", "opencode", "kimi"];
const APP_IDS = ["claude-desktop", "claude-duet", "kimi-app", "grok-bot", "gemini-app", "chatgpt"];
const ALL_BINS = ["claude", "codex", "gemini", "grok", "qwen", "agy", "opencode", "kimi"];
const ALL_APPS = ["Claude.app", "Claude Duet.app", "Kimi.app", "Grok Bot.app", "Gemini.app", "ChatGPT.app"];
const COMMAND_KEYS = ["add_command", "add_args", "login_command", "login_args"];
const byId = (clients) => Object.fromEntries(clients.map((c) => [c.id, c]));

test("connect lists every known tool; one that is not found has no command and no steps", async () => {
  const r = await call(["connect", "--url", WORKER_URL]);
  assert.equal(r.code, 0);
  assert.deepEqual(r.json.clients.map((c) => c.id), [...CLI_IDS, ...APP_IDS]);
  for (const c of r.json.clients) {
    assert.deepEqual(Object.keys(c), ["id", "name", "kind", "detected"], c.id);
    assert.equal(c.detected, false);
    assert.equal(c.kind, CLI_IDS.includes(c.id) ? "cli" : "app");
    assert.ok(c.name);
  }
  assert.match(r.json.next_action, /ask which to connect/);
});

test("a detected command line tool carries its add and login commands with the real address, as text and as argument arrays", async () => {
  const r = await call(["connect", "--url", WORKER_URL], { detect: fakeDetect(["claude", "codex"]) });
  const c = byId(r.json.clients);
  assert.deepEqual(r.json.clients.filter((x) => x.detected).map((x) => x.id), ["claude", "codex"]);
  assert.deepEqual(c.claude.add_args, ["claude", "mcp", "add", "--transport", "http", "--scope", "user", "gmail-accounts", MCP]);
  assert.deepEqual(c.claude.login_args, ["claude", "mcp", "login", "gmail-accounts"]);
  assert.deepEqual(c.codex.add_args, ["codex", "mcp", "add", "gmail-accounts", "--url", MCP]);
  assert.deepEqual(c.codex.login_args, ["codex", "mcp", "login", "gmail-accounts"]);
  for (const id of ["claude", "codex"]) {
    assert.equal(c[id].add_command, c[id].add_args.join(" "));
    assert.equal(c[id].login_command, c[id].login_args.join(" "));
    assert.ok(!("manual_steps" in c[id]));
  }
  for (const x of r.json.clients.filter((x) => !x.detected)) for (const k of [...COMMAND_KEYS, "manual_steps"]) assert.ok(!(k in x), `${x.id} ${k}`);
});

test("a tool with no sign-in subcommand gets an add command and steps; a tool with no add subcommand gets no add command", async () => {
  const c = byId(listClients(fakeDetect(ALL_BINS), "postie", MCP));
  assert.deepEqual(c.gemini.add_args, ["gemini", "mcp", "add", "--transport", "http", "--scope", "user", "postie", MCP]);
  assert.deepEqual(c.grok.add_args, ["grok", "mcp", "add", "--transport", "http", "postie", MCP]);
  assert.deepEqual(c.qwen.add_args, ["qwen", "mcp", "add", "--transport", "http", "--scope", "user", "postie", MCP]);
  assert.deepEqual(c.agy.add_args, ["agy", "mcp", "add", "postie", MCP]);
  for (const id of ["gemini", "grok", "qwen", "agy"]) {
    assert.ok(!("login_command" in c[id]) && !("login_args" in c[id]), id);
    assert.ok(c[id].manual_steps.join(" ").includes("postie"), id);
    assert.match(c[id].manual_steps.join(" "), /owner address/, id);
  }
  assert.ok(!("add_command" in c.opencode) && !("add_args" in c.opencode));
  assert.deepEqual(c.opencode.login_args, ["opencode", "mcp", "auth", "postie"]);
  assert.ok(c.opencode.manual_steps.join(" ").includes(MCP));
  for (const k of COMMAND_KEYS) assert.ok(!(k in c.kimi), k);
  assert.equal(c.kimi.manual_steps.length, 2);
  assert.ok(c.kimi.manual_steps[0].includes(MCP));
});

test("apps carry steps for the person and never a command", () => {
  const clients = listClients(fakeDetect(ALL_APPS), "postie", MCP);
  const apps = clients.filter((c) => c.kind === "app");
  assert.deepEqual(apps.map((c) => c.id), APP_IDS);
  for (const a of apps) {
    assert.equal(a.detected, true, a.id);
    for (const k of COMMAND_KEYS) assert.ok(!(k in a), `${a.id} ${k}`);
    assert.ok(a.manual_steps.length >= 2 && a.manual_steps.length <= 3, a.id);
  }
  for (const id of ["claude-desktop", "kimi-app", "grok-bot", "gemini-app", "chatgpt"]) assert.ok(byId(apps)[id].manual_steps.join(" ").includes(MCP), id);
  assert.ok(clients.filter((c) => c.kind === "cli").every((c) => !c.detected));
});

test("every command argument is shell-inert, and --name is the connector name in each one", async () => {
  const r = await call(["connect", "--url", WORKER_URL, "--name", "my-hub"], { detect: fakeDetect([...ALL_BINS, ...ALL_APPS]) });
  let seen = 0;
  for (const c of r.json.clients) {
    for (const k of ["add_args", "login_args"]) {
      if (!c[k]) continue;
      seen++;
      for (const a of c[k]) assert.match(a, /^[A-Za-z0-9_.:/=-]+$/, `${c.id} ${k}`);
      assert.ok(c[k].includes("my-hub"), `${c.id} ${k}`);
      assert.ok(!c[k].includes("gmail-accounts"));
    }
    if (c.add_args) assert.ok(c.add_args.includes(MCP), c.id);
  }
  assert.equal(seen, 9);
});

test("a bad connector address or name is refused before any command is built, without echoing it", () => {
  const detect = fakeDetect(ALL_BINS);
  for (const bad of [
    "http://x.example.test/mcp", "http://localhost:8787/mcp", "https://x.example.test", "https://x.example.test/", "https://x.example.test/other",
    "https://x.example.test/mcp x", " https://x.example.test/mcp", "https://x.example.test/mcp;id", "https://x.example.test/mcp&&id",
    "https://x.example.test/mcp|id", "https://$(id).example.test/mcp", "https://`id`.example.test/mcp", "https://x.example.test/mcp'", 'https://x.example.test/mcp"',
    "https://x.example.test/mcp\nid", "https://user:pw@x.example.test/mcp", "https://x.example.test/mcp?a=1", "https://x.example.test/mcp#f",
    "https://X.example.test/mcp", "https:///mcp", "--url", "", null, undefined, 5,
  ]) {
    for (const fn of [() => checkConnectorUrl(bad), () => listClients(detect, "postie", bad)]) {
      assert.throws(fn, (e) => {
        assert.ok(e instanceof ValidationError, JSON.stringify(bad));
        if (typeof bad === "string" && bad) assert.ok(!e.message.includes(bad));
        return true;
      }, JSON.stringify(bad));
    }
  }
  for (const name of ["a b", "-x", "a;b", "$(id)", "", undefined]) assert.throws(() => listClients(detect, name, MCP), ValidationError, String(name));
  assert.equal(detect.asked.length, 0, "nothing is looked up for a refused address");
  for (const ok of ["https://x.example.test/mcp", "https://x.example.test:8443/mcp", "https://my-hub.me.workers.dev/mcp"]) assert.equal(checkConnectorUrl(ok), ok);
});

test("connect on a local test address builds no client commands, keeps the rest and says why the list is empty", async () => {
  for (const url of ["http://localhost:8787", "http://[::1]:8787", "https://[::1]:8443"]) {
    const detect = fakeDetect([...ALL_BINS, ...ALL_APPS]);
    const r = await call(["connect", "--url", url], { detect });
    assert.equal(r.code, 0, url);
    assert.equal(r.json.ok, true, url);
    assert.deepEqual(r.json.clients, [], url);
    assert.equal(r.json.mcp_url, `${url}/mcp`);
    assert.equal(r.json.claude_code, `claude mcp add --transport http gmail-accounts ${url}/mcp`);
    assert.equal(detect.asked.length, 0, url);
    assert.match(r.json.next_action, /clients is empty: .*local test address/, url);
    assert.match(r.json.next_action, /Use claude_ai, claude_code and codex instead/, url);
    assert.doesNotMatch(r.json.next_action, /detected clients|ask which to connect/, url);
  }
});

test("a tool with a sign-in command and no add command has its steps first, in its own text and in next_action", async () => {
  const r = await call(["connect", "--url", WORKER_URL], { detect: fakeDetect(ALL_BINS) });
  const addedByHand = r.json.clients.filter((c) => c.login_command && !c.add_command);
  assert.deepEqual(addedByHand.map((c) => c.id), ["opencode"]);
  for (const c of addedByHand) assert.match(c.manual_steps[0], /^Do this before the sign-in command/, c.id);
  assert.match(r.json.next_action, /add_command, then its login_command, then read out its manual_steps/);
  assert.match(r.json.next_action, /no add_command, the person does the manual_steps first/);
});

test("connect says to use clients and not the older claude_code and codex fields as well", async () => {
  const r = await call(["connect", "--url", WORKER_URL], { detect: fakeDetect(["claude", "codex"]) });
  assert.match(r.json.next_action, /use clients and do not also run claude_code or codex/);
});

test("the setup pages say what connect does", () => {
  const read = (file) => readFileSync(new URL(`../../${file}`, import.meta.url), "utf8");
  const step7 = read("AI-AUTO-SETUP.md").split(/^## 7\. .*$/m)[1].split(/^## 8\. /m)[0];
  assert.match(step7, /no `add_command` is added by hand: the person does its `manual_steps` first, and you run its `login_command` only after that/);
  assert.match(step7, /no `clients`.*legacy command.*`command` followed by `login`/);
  assert.match(step7, /Use `clients` and do not run those as well/);
  assert.match(step7, /Apps are only looked for on a Mac/);
  assert.match(step7, /This command only looks/);
  assert.doesNotMatch(step7, /installer only looks/);
  for (const file of ["README.md", "docs/setup.md", "site/guide.html"]) {
    const lines = read(file).split("\n").filter((l) => l.includes("postie-mcp connect --url"));
    assert.equal(lines.length, 1, file);
    assert.match(lines[0], /on a Mac, apps in the Applications folder/, file);
  }
});

test("connect only looks: it starts no process, whatever is detected", async () => {
  const runner = makeRunner({ hasClaude: true });
  const detect = fakeDetect([...ALL_BINS, ...ALL_APPS]);
  const r = await call(["connect", "--url", WORKER_URL], { runner, detect });
  assert.equal(r.code, 0);
  assert.ok(r.json.clients.every((c) => c.detected));
  assert.equal(runner.calls.length, 0);
  assert.deepEqual(detect.asked, [...ALL_BINS.map((b) => `bin:${b}`), ...ALL_APPS.map((a) => `app:${a}`)]);
});

test("detection reads file names on PATH and in the applications folder, and nothing else", () => {
  const root = mkdtempSync(join(tmpdir(), "cli-detect-"));
  try {
    const bin = join(root, "bin");
    const apps = join(root, "apps");
    mkdirSync(bin);
    mkdirSync(join(apps, "Claude.app"), { recursive: true });
    mkdirSync(join(bin, "gemini"));
    writeFileSync(join(bin, "claude"), "", { mode: 0o755 });
    writeFileSync(join(bin, "codex"), "", { mode: 0o644 });
    writeFileSync(join(bin, "qwen.cmd"), "", { mode: 0o755 });
    const env = { PATH: [join(root, "missing"), bin].join(delimiter) };
    const mac = realDetect({ env, platform: "darwin", appsDir: apps });
    assert.equal(mac.hasBinary("claude"), true);
    // Windows has no executable bit.
    if (process.platform !== "win32") assert.equal(mac.hasBinary("codex"), false, "not executable");
    assert.equal(mac.hasBinary("gemini"), false, "a directory");
    assert.equal(mac.hasBinary("qwen"), false);
    assert.equal(mac.hasBinary("grok"), false);
    assert.equal(mac.hasApp("Claude.app"), true);
    assert.equal(mac.hasApp("Gemini.app"), false);
    assert.equal(realDetect({ env, platform: "linux", appsDir: apps }).hasApp("Claude.app"), false);
    assert.equal(realDetect({ env: {}, platform: "darwin", appsDir: apps }).hasBinary("claude"), false);
    if (process.platform !== "win32") {
      // The path separator is the host's, so the Windows extension rule is only exercised with a single PATH entry.
      assert.equal(realDetect({ env: { PATH: bin }, platform: "win32", appsDir: apps }).hasBinary("qwen"), true);
    }
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test("connect from the real entry point finds a tool on PATH and prints its command in one JSON object", { skip: process.platform === "win32" }, () => {
  const root = mkdtempSync(join(tmpdir(), "cli-connect-"));
  try {
    writeFileSync(join(root, "codex"), "#!/bin/sh\nexit 1\n", { mode: 0o755 });
    const bin = fileURLToPath(new URL("../bin.mjs", import.meta.url));
    const r = spawnSync(process.execPath, [bin, "connect", "--url", "https://x.me.workers.dev", "--name", "my-hub"], { encoding: "utf8", timeout: 30000, env: { PATH: root } });
    assert.equal(r.status, 0, r.stderr);
    const c = byId(JSON.parse(r.stdout).clients);
    assert.equal(c.codex.detected, true);
    assert.deepEqual(c.codex.add_args, ["codex", "mcp", "add", "my-hub", "--url", "https://x.me.workers.dev/mcp"]);
    for (const id of CLI_IDS.filter((i) => i !== "codex")) assert.equal(c[id].detected, false, id);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});
