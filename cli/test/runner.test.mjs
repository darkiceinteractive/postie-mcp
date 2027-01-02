import { test } from "node:test";
import assert from "node:assert/strict";
import { realRunner, spawnOptions } from "../lib/runner.mjs";

test("on Windows npx runs through a shell only when every argument is shell-inert", () => {
  const ok = spawnOptions(["npx", "wrangler", "secret", "put", "GOOGLE_CLIENT_ID", "--name", "my-hub", "--format", "json", "--url=https://a.example.test:8787/x@y"], { platform: "win32" });
  assert.equal(ok.file, "npx.cmd");
  assert.equal(ok.opts.shell, true);
  for (const bad of ["a b", "a&b", "a|b", "a;b", "a`b", "$(x)", "a>b", "a^b", "a%b", "a\"b", "a'b", "a\nb", "", "a(b)", "a*b", "!x"]) {
    assert.throws(() => spawnOptions(["npx", "wrangler", "--name", bad], { platform: "win32" }), /unsafe argument/, JSON.stringify(bad));
  }
});

test("no shell and no argument check off Windows or for other programs", () => {
  const unix = spawnOptions(["npx", "wrangler", "--name", "a b"], { platform: "linux" });
  assert.equal(unix.file, "npx");
  assert.equal(unix.opts.shell, undefined);
  const other = spawnOptions([process.execPath, "bin.js", "a b"], { platform: "win32" });
  assert.equal(other.opts.shell, undefined);
});

test("stdio per mode: tee keeps the terminal's stdin and pipes the output", () => {
  const stdio = (mode) => spawnOptions(["x"], { mode }).opts.stdio;
  assert.deepEqual(stdio("capture"), ["pipe", "pipe", "pipe"]);
  assert.deepEqual(stdio("tee"), ["inherit", "pipe", "pipe"]);
  assert.equal(stdio("inherit"), "inherit");
});

test("a command that does not exist resolves with 127 instead of rejecting", async () => {
  const r = await realRunner(["definitely-not-a-command-xyz"], { mode: "capture" });
  assert.equal(r.code, 127);
});

test("tee mode captures the output and echoes it as it arrives with secret values redacted", async () => {
  const sinks = { out: { text: "", write(t) { this.text += t; } }, err: { text: "", write(t) { this.text += t; } } };
  const script = "console.log('deployed https://a.workers.dev SECRETVAL-9'); console.error('warn SECRETVAL-9');";
  const r = await realRunner([process.execPath, "-e", script], { mode: "tee", redactValues: ["SECRETVAL-9"], sinks });
  assert.equal(r.code, 0);
  assert.match(r.stdout, /https:\/\/a\.workers\.dev SECRETVAL-9/, "the captured output is complete, for URL extraction");
  assert.equal(sinks.out.text, "deployed https://a.workers.dev [redacted]\n");
  assert.equal(sinks.err.text, "warn [redacted]\n");
});

test("the Windows npx fallback passes the comma-separated area list in quotes", () => {
  const { args } = spawnOptions(["npx", "wrangler", "deploy", "--var", "POSTIE_AREAS:mail,calendar"], { platform: "win32" });
  assert.deepEqual(args, ["wrangler", "deploy", "--var", "\"POSTIE_AREAS:mail,calendar\""]);
});
