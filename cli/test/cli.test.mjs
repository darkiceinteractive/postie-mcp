import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { readFileSync, mkdtempSync, writeFileSync, cpSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
import { nodeVersionOk, jsonCommandOf, JSON_COMMANDS } from "../node-check.mjs";

const BIN = fileURLToPath(new URL("../bin.mjs", import.meta.url));
const NODE_CHECK = fileURLToPath(new URL("../node-check.mjs", import.meta.url));
const PKG = JSON.parse(readFileSync(fileURLToPath(new URL("../../package.json", import.meta.url)), "utf8"));
const run = (args, input) => spawnSync(process.execPath, [BIN, ...args], { encoding: "utf8", input, timeout: 30000, env: { PATH: process.env.PATH } });

test("--help and --version work from the real entry point and use the package name", () => {
  const h = run(["--help"]);
  assert.equal(h.status, 0);
  assert.ok(h.stdout.includes(PKG.name));
  const v = run(["--version"]);
  assert.equal(v.status, 0);
  assert.equal(v.stdout.trim(), PKG.version);
});

test("google-steps runs end to end with no network and prints one JSON object", () => {
  const r = run(["google-steps", "--url", "https://x.me.workers.dev"]);
  assert.equal(r.status, 0);
  assert.equal(JSON.parse(r.stdout).ok, true);
});

test("usage error exits 2: text for an unknown command, one JSON object for a JSON command", () => {
  const nope = run(["nope"]);
  assert.equal(nope.status, 2);
  assert.equal(nope.stdout, "");
  assert.ok(nope.stderr.length > 0);
  const verify = run(["verify"]);
  assert.equal(verify.status, 2);
  assert.equal(verify.stderr, "");
  const j = JSON.parse(verify.stdout);
  assert.deepEqual([j.command, j.ok], ["verify", false]);
});

test("<json-command> --help prints one JSON object from the real entry point", () => {
  const r = run(["check", "--help"]);
  assert.equal(r.status, 0);
  const j = JSON.parse(r.stdout);
  assert.deepEqual([j.command, j.ok], ["check", true]);
  assert.ok(j.help.includes(PKG.name));
});

test("a project that fails to load is one JSON object on stdout for a JSON command, exit 1, and text for others", () => {
  const root = mkdtempSync(join(tmpdir(), "cli-load-"));
  try {
    writeFileSync(join(root, "package.json"), JSON.stringify({ name: "@scope/pkg", version: "1.0.0" }));
    writeFileSync(join(root, "wrangler.jsonc"), '{ "name": "a b" }');
    cpSync(dirname(BIN), join(root, "cli"), { recursive: true, filter: (src) => basename(src) !== "test" });
    const bin = join(root, "cli", "bin.mjs");
    const json = spawnSync(process.execPath, [bin, "check"], { encoding: "utf8", timeout: 30000 });
    assert.equal(json.status, 1);
    assert.equal(json.stderr, "");
    const j = JSON.parse(json.stdout);
    assert.deepEqual([j.command, j.ok], ["check", false]);
    assert.match(j.error, /usable Worker name/);
    const text = spawnSync(process.execPath, [bin], { encoding: "utf8", timeout: 30000 });
    assert.equal(text.status, 1);
    assert.equal(text.stdout, "");
    assert.match(text.stderr, /usable Worker name/);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test("the Node check logic answers for old versions and JSON commands without touching lib/", () => {
  assert.equal(nodeVersionOk("22.11.9"), false);
  assert.equal(nodeVersionOk("22.12.0"), true);
  assert.equal(nodeVersionOk("18.0.0"), false);
  assert.equal(nodeVersionOk("24.1.0"), true);
  assert.equal(jsonCommandOf(["verify", "--url", "x"]), "verify");
  assert.equal(jsonCommandOf(["--name", "setup", "check"]), "check");
  assert.equal(jsonCommandOf(["--name=x", "deploy", "--bogus"]), "deploy");
  for (const argv of [[], ["setup"], ["nope"], ["--help"], ["--name", "x"]]) assert.equal(jsonCommandOf(argv), null, argv.join(" "));
  assert.deepEqual(JSON_COMMANDS.slice().sort(), ["check", "connect", "deploy", "doctor", "google-steps", "microsoft-steps", "secrets", "verify", "zoho-steps"]);
});

test("bin.mjs checks the Node version before importing lib/, and avoids syntax an old Node cannot parse", () => {
  const strip = (file) => readFileSync(file, "utf8").replace(/\/\/.*$/gm, "");
  const bin = strip(BIN);
  assert.ok(!/^\s*import\b[^;]*["']\.\/lib\//m.test(bin), "no static import of lib/");
  assert.ok(!/^await\b/m.test(bin), "no top-level await");
  assert.ok(bin.indexOf("nodeVersionOk(") < bin.indexOf('import("./lib/'), "version check precedes the first dynamic import");
  for (const [name, src] of [["bin.mjs", bin], ["node-check.mjs", strip(NODE_CHECK)]]) {
    assert.ok(!/\?\.|\?\?/.test(src), `${name} uses ?. or ??`);
  }
  assert.ok(!/^import\b.*from\s+["']\.\/lib\//m.test(strip(NODE_CHECK)));
});

test("secrets rejects a bad stdin payload before running wrangler", () => {
  const r = run(["secrets", "--stdin"], "not json");
  assert.equal(r.status, 1);
  assert.equal(JSON.parse(r.stdout).ok, false);
});

test("the entry file is executable-style ESM with a node shebang", () => {
  assert.ok(readFileSync(BIN, "utf8").startsWith("#!/usr/bin/env node\n"));
});
