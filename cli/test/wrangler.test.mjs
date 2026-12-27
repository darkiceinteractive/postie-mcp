import { test } from "node:test";
import assert from "node:assert/strict";
import { parseSecretNames, extractWorkersUrl, loginState, isWorkerMissing } from "../lib/wrangler.mjs";
import { parseWorkerName, stripJsonc, resolveWranglerCmd, loadProject } from "../lib/project.mjs";
import { createRequire } from "node:module";
import { readFileSync, existsSync, mkdtempSync, writeFileSync, unlinkSync, rmdirSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, sep } from "node:path";
import { registrableDomain } from "../lib/google.mjs";

test("secret list parsing never guesses an empty list", () => {
  assert.deepEqual(parseSecretNames("[]\n"), new Set());
  assert.deepEqual(parseSecretNames('note\n[{"name": "TOKEN_KEY"}]\n'), new Set(["TOKEN_KEY"]));
  assert.deepEqual(parseSecretNames(' tip: update wrangler [now]\n[{"name": "A", "type": "secret_text"}, {"name": "B"}]\n'), new Set(["A", "B"]));
  for (const bad of ["", "not json at all", '[]\n[{"name": "TOKEN_KEY"}]', '[warn] old version\n[{"name": "TOKEN_KEY"}]',
    '{"name": "TOKEN_KEY"}', '["TOKEN_KEY"]', '[{"type": "secret_text"}]', undefined, null]) {
    assert.equal(parseSecretNames(bad), null, String(bad));
  }
});

// The first text is what wrangler 4.171.0 prints for `secret list` on a Worker that does not exist, and the last two are its other failures.
test("only wrangler's own wording for a missing Worker counts as missing", () => {
  const error = (text) => ({ code: 1, stdout: "\n", stderr: `\x1b[31m\u2718 \x1b[41;31m[\x1b[41;97mERROR\x1b[41;31m]\x1b[0m \x1b[1m${text}` });
  assert.equal(isWorkerMissing(error('Worker "my-hub" not found.\x1b[0m\n\n  \n  If this is a new Worker, run `wrangler deploy` first to create it.')), true);
  assert.equal(isWorkerMissing(error("A request to the Cloudflare API (/accounts/0/workers/scripts/my-hub/secrets) failed.\x1b[0m\n\n  This Worker does not exist on your account. [code: 10007]")), true);
  for (const text of ["", "wrangler: command not found", "getaddrinfo ENOTFOUND api.cloudflare.com",
    "More than one account available but unable to select one in non-interactive mode.",
    "A request to the Cloudflare API (/accounts/0/workers/scripts/my-hub/secrets) failed.\x1b[0m\n\n  Authentication error [code: 10000]",
    "A request to the Cloudflare API (/accounts/0/workers/scripts/my-hub/secrets) failed.\x1b[0m\n\n  internal error [code: 10001]"]) {
    assert.equal(isWorkerMissing(error(text)), false, text);
  }
});

test("workers.dev URL is extracted from deploy output", () => {
  assert.equal(extractWorkersUrl("Deployed gmail-accounts triggers (1.2 sec)\n  https://gmail-accounts.me.workers.dev\nVersion ID: abc"), "https://gmail-accounts.me.workers.dev");
  assert.equal(extractWorkersUrl("see https://dash.cloudflare.com/x then https://a-b.c-d.workers.dev."), "https://a-b.c-d.workers.dev");
  assert.equal(extractWorkersUrl("no url here, only https://dash.cloudflare.com"), null);
  assert.equal(extractWorkersUrl(""), null);
});

test("worker name is read from wrangler.jsonc with comments and trailing commas", () => {
  const text = `{
    // the worker
    "name": "my-hub", /* block */
    "note": "has // not a comment and \\"quotes\\"",
    "list": [1, 2,],
  }`;
  assert.equal(parseWorkerName(text), "my-hub");
  assert.equal(parseWorkerName('{"main": "x"}'), null);
  assert.equal(parseWorkerName("{ broken"), null);
  assert.equal(JSON.parse(stripJsonc('{"a": "http://x//y",}')).a, "http://x//y");
});

// A fake wrangler: `json` answers whoami --json, `plain` answers whoami. Returns the sub-commands that were run.
function whoamiCtx(json, plain) {
  const calls = [];
  const run = async (cmd) => {
    calls.push(cmd.includes("--json") ? "json" : "plain");
    return cmd.includes("--json") ? json : plain;
  };
  return { ctx: { run, wranglerCmd: ["wrangler"], projectDir: "/proj" }, calls };
}
const LOGGED_IN_TEXT = { code: 0, stdout: "You are logged in", stderr: "" };

test("loginState: whoami --json exiting 0 with loggedIn false is logged out, without asking the text check", async () => {
  const { ctx, calls } = whoamiCtx({ code: 0, stdout: '{"loggedIn":false}', stderr: "" }, LOGGED_IN_TEXT);
  assert.equal(await loginState(ctx), false);
  assert.deepEqual(calls, ["json"]);
});

test("loginState: loggedIn true, JSON without the field, and non-JSON output", async () => {
  let w = whoamiCtx({ code: 0, stdout: '{"loggedIn":true}', stderr: "" }, { code: 0, stdout: "You are not authenticated", stderr: "" });
  assert.equal(await loginState(w.ctx), true);
  assert.deepEqual(w.calls, ["json"]);
  // No usable field: the plain-text answer decides, in both directions.
  for (const stdout of ['{"email":"a@example.test"}', "{}", "banner text", '{"loggedIn":"no"}']) {
    w = whoamiCtx({ code: 0, stdout, stderr: "" }, { code: 0, stdout: "You are not authenticated", stderr: "" });
    assert.equal(await loginState(w.ctx), false, stdout);
    assert.deepEqual(w.calls, ["json", "plain"]);
    w = whoamiCtx({ code: 0, stdout, stderr: "" }, LOGGED_IN_TEXT);
    assert.equal(await loginState(w.ctx), true, stdout);
  }
  // Non-zero exit (logged out, or an old wrangler that rejects the flag): the plain-text answer decides.
  w = whoamiCtx({ code: 1, stdout: "", stderr: "Unknown argument: json" }, LOGGED_IN_TEXT);
  assert.equal(await loginState(w.ctx), true);
});

test("authorized domain is the registrable domain", () => {
  assert.equal(registrableDomain("https://gmail-accounts.me.workers.dev"), "me.workers.dev");
  assert.equal(registrableDomain("https://mail.example.com"), "example.com");
  assert.equal(registrableDomain("https://mail.example.co.uk"), "example.co.uk");
  assert.equal(registrableDomain("https://example.com"), "example.com");
});

test("an installed wrangler resolves to its own bin under node_modules, run with the current node", () => {
  let installed;
  try {
    installed = createRequire(import.meta.url).resolve("wrangler/package.json");
  } catch {
    assert.fail("wrangler is not installed: run `npm install` in the project root (the folder above cli/) before running these tests");
  }
  const cmd = resolveWranglerCmd();
  assert.equal(cmd.length, 2, JSON.stringify(cmd));
  assert.equal(cmd[0], process.execPath);
  const bin = JSON.parse(readFileSync(installed, "utf8")).bin;
  assert.equal(cmd[1], join(dirname(installed), typeof bin === "string" ? bin : bin.wrangler));
  assert.ok(cmd[1].split(sep).includes("node_modules"), cmd[1]);
  assert.ok(cmd[1].split(sep).includes("wrangler"), cmd[1]);
  assert.ok(existsSync(cmd[1]));
});

test("wrangler falls back to npx only when it cannot be resolved", () => {
  const failing = () => {
    throw new Error("Cannot find module");
  };
  assert.deepEqual(resolveWranglerCmd(failing), ["npx", "wrangler"]);
  const dir = mkdtempSync(join(tmpdir(), "wr-"));
  const pkg = join(dir, "package.json");
  writeFileSync(pkg, JSON.stringify({ name: "wrangler", bin: { other: "x.js" } }));
  try {
    assert.deepEqual(resolveWranglerCmd(() => pkg), ["npx", "wrangler"], "a package without a wrangler bin also falls back");
    writeFileSync(pkg, JSON.stringify({ name: "wrangler", bin: { wrangler: "bin/w.js" } }));
    assert.deepEqual(resolveWranglerCmd(() => pkg), [process.execPath, join(dir, "bin/w.js")]);
  } finally {
    unlinkSync(pkg);
    rmdirSync(dir);
  }
});

function withProject(files, fn) {
  const dir = mkdtempSync(join(tmpdir(), "proj-"));
  for (const [f, text] of Object.entries(files)) writeFileSync(join(dir, f), text);
  try {
    return fn(dir);
  } finally {
    for (const f of Object.keys(files)) unlinkSync(join(dir, f));
    rmdirSync(dir);
  }
}

test("the Worker name from wrangler.jsonc is validated, then the package name, then loading fails", () => {
  const pkg = (name) => JSON.stringify({ name, version: "1.0.0" });
  const cfg = (name) => `{ // x\n "name": ${JSON.stringify(name)} }`;
  assert.equal(withProject({ "package.json": pkg("pkg-name"), "wrangler.jsonc": cfg("my-hub") }, (d) => loadProject(d).workerName), "my-hub");
  for (const bad of ["-x", "--env=prod", "a b", "a;b", "a\nb"]) {
    assert.equal(withProject({ "package.json": pkg("pkg-name"), "wrangler.jsonc": cfg(bad) }, (d) => loadProject(d).workerName), "pkg-name", bad);
  }
  assert.equal(withProject({ "package.json": pkg("pkg_name") }, (d) => loadProject(d).workerName), "pkg_name");
  for (const [p, c] of [["-bad", "-x"], ["@scope/pkg", "a b"]]) {
    assert.throws(() => withProject({ "package.json": pkg(p), "wrangler.jsonc": cfg(c) }, (d) => loadProject(d)), /usable Worker name/);
  }
});
