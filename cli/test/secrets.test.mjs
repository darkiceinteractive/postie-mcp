import { test } from "node:test";
import assert from "node:assert/strict";
import { call, makeRunner, SECRET_ENV } from "./support.mjs";
import { genKey } from "../lib/validate.mjs";
import { applySecrets } from "../lib/secrets.mjs";

const names = (r) => r.puts.map((c) => c.cmd[3]);

test("secrets go to wrangler on stdin, never argv, stdout or stderr", async () => {
  const runner = makeRunner();
  const deployed = await call(["deploy", "--areas", "mail", "--yes"], { runner });
  const r = await call(["secrets"], { runner, env: SECRET_ENV });
  assert.equal(r.code, 0);
  assert.deepEqual(new Set(names(runner)), new Set(["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"]));
  assert.equal(r.json.secrets.TOKEN_KEY, "kept");
  const generated = runner.puts.find((c) => c.cmd[3] === "TOKEN_KEY").input;
  assert.equal(Buffer.from(generated, "base64").length, 32);
  const values = [...Object.values(SECRET_ENV), generated];
  for (const c of runner.calls) for (const v of values) assert.ok(!c.cmd.join(" ").includes(v));
  for (const v of values) assert.ok(!r.raw.includes(v) && !deployed.raw.includes(v));
  assert.equal(runner.puts.find((c) => c.cmd[3] === "GOOGLE_CLIENT_SECRET").input, SECRET_ENV.GOOGLE_CLIENT_SECRET);
});

test("next_action tells the person to verify with the printed Worker URL, with no unfilled placeholder", async () => {
  const r = await call(["secrets"], { runner: makeRunner({ existing: ["TOKEN_KEY"] }), env: SECRET_ENV });
  assert.equal(r.code, 0);
  assert.match(r.json.next_action, /verify with --url set to the Worker URL printed by deploy/);
  assert.ok(!/[<>]/.test(r.json.next_action), r.json.next_action);
  const withUrl = await applySecrets(
    { run: makeRunner(), wranglerCmd: ["wrangler"], projectDir: "/proj", workerName: "w" },
    { GOOGLE_CLIENT_ID: "id-1234", GOOGLE_CLIENT_SECRET: "sec-1234", OWNER_EMAILS: "a@example.test" },
    { existing: new Set(["TOKEN_KEY"]), url: "https://w.me.workers.dev" });
  assert.match(withUrl[0].next_action, /verify --url https:\/\/w\.me\.workers\.dev$/);
});

test("an existing TOKEN_KEY is kept and never regenerated", async () => {
  const runner = makeRunner({ existing: ["TOKEN_KEY"] });
  const r = await call(["secrets"], { runner, env: SECRET_ENV });
  assert.equal(r.code, 0);
  assert.equal(r.json.secrets.TOKEN_KEY, "kept");
  assert.ok(!names(runner).includes("TOKEN_KEY"));
});

test("a banner before the JSON array is tolerated", async () => {
  const runner = makeRunner({ listOutput: ' tip: update wrangler [now]\n[{"name": "TOKEN_KEY", "type": "secret_text"}]\n' });
  const r = await call(["secrets"], { runner, env: SECRET_ENV });
  assert.equal(r.code, 0);
  assert.equal(r.json.secrets.TOKEN_KEY, "kept");
  assert.ok(!names(runner).includes("TOKEN_KEY"));
});

test("an unparseable secret list fails closed", async () => {
  for (const listOutput of ["not json at all", "", "{}", '[{"type": "x"}]']) {
    const runner = makeRunner({ listOutput });
    const r = await call(["secrets"], { runner, env: SECRET_ENV });
    assert.equal(r.code, 1, listOutput);
    assert.equal(r.json.ok, false);
    assert.ok(r.json.next_action);
    assert.deepEqual(runner.puts, []);
  }
});

test("a failing secret list also stops everything", async () => {
  const runner = makeRunner({ fail: ["secret list"] });
  const r = await call(["secrets"], { runner, env: SECRET_ENV });
  assert.equal(r.code, 1);
  assert.deepEqual(runner.puts, []);
});

test("a supplied TOKEN_KEY needs --rotate-token-key when one exists", async () => {
  const key = genKey();
  const env = { ...SECRET_ENV, TOKEN_KEY: key };
  let runner = makeRunner({ existing: ["TOKEN_KEY"] });
  let r = await call(["secrets"], { runner, env });
  assert.equal(r.code, 1);
  assert.match(r.json.error, /linked again/);
  assert.deepEqual(runner.puts, []);
  assert.ok(!r.raw.includes(key));
  runner = makeRunner({ existing: ["TOKEN_KEY"] });
  r = await call(["secrets", "--rotate-token-key"], { runner, env });
  assert.equal(r.code, 0);
  assert.equal(r.json.secrets.TOKEN_KEY, "replaced");
  assert.match(r.json.next_action, /linked again/);
  assert.equal(runner.puts.find((c) => c.cmd[3] === "TOKEN_KEY").input, key);
});

test("--rotate-token-key without a supplied key generates a new one and reports rotated", async () => {
  const runner = makeRunner({ existing: ["TOKEN_KEY"] });
  const r = await call(["secrets", "--rotate-token-key"], { runner, env: SECRET_ENV });
  assert.equal(r.code, 0);
  assert.equal(r.json.secrets.TOKEN_KEY, "rotated");
  assert.match(r.json.next_action, /every linked account must be linked again/);
  const fresh = runner.puts.find((c) => c.cmd[3] === "TOKEN_KEY").input;
  assert.equal(Buffer.from(fresh, "base64").length, 32);
  assert.ok(!r.raw.includes(fresh));
});

test("a rerun with no new values keeps all secrets and puts nothing", async () => {
  const runner = makeRunner({ existing: ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"] });
  const r = await call(["secrets"], { runner, env: {} });
  assert.equal(r.code, 0);
  assert.deepEqual(runner.puts, []);
  assert.deepEqual(Object.values(r.json.secrets), ["kept", "kept", "kept", "kept"]);
});

test("missing required values fail before anything is set", async () => {
  const runner = makeRunner({ existing: ["TOKEN_KEY"] });
  const r = await call(["secrets"], { runner, env: {} });
  assert.equal(r.code, 1);
  assert.deepEqual(new Set(r.json.missing), new Set(["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS"]));
  assert.deepEqual(runner.puts, []);
});

test("control characters are rejected without echoing the value", async () => {
  for (const bad of ["a@example.test\nOWNER_EMAILS=x@example.test", "a\rb", "a\0b", "a\x0bb", "a\x85b", "a b"]) {
    const runner = makeRunner();
    const r = await call(["secrets"], { runner, env: { ...SECRET_ENV, OWNER_EMAILS: bad } });
    assert.equal(r.code, 1);
    assert.match(r.json.error, /OWNER_EMAILS/);
    assert.ok(!r.raw.includes("x@example.test"));
    assert.equal(runner.calls.length, 0);
  }
  const r = await call(["secrets", "--stdin"], { stdin: JSON.stringify({ ...SECRET_ENV, GOOGLE_CLIENT_ID: "a\nb" }) });
  assert.equal(r.code, 1);
  assert.match(r.json.error, /GOOGLE_CLIENT_ID/);
});

test("secrets can arrive as JSON on stdin", async () => {
  const runner = makeRunner({ existing: ["TOKEN_KEY"] });
  const r = await call(["secrets", "--stdin"], { runner, stdin: JSON.stringify(SECRET_ENV) });
  assert.equal(r.code, 0);
  assert.ok(!r.raw.includes(SECRET_ENV.GOOGLE_CLIENT_SECRET));
});

test("a put failure does not leak the value, even when wrangler echoes it", async () => {
  class Leaky {
    calls = [];
    async run(cmd, o) {
      this.calls.push(cmd);
      if (cmd[1] === "secret" && cmd[2] === "list") return { code: 0, stdout: '[{"name": "TOKEN_KEY"}]', stderr: "" };
      if (cmd[1] === "secret" && cmd[2] === "put") return { code: 1, stdout: "", stderr: "x".repeat(250) + "bad value " + o.input + " rejected" };
      return { code: 0, stdout: "", stderr: "" };
    }
  }
  const leaky = new Leaky();
  const r = await call(["secrets"], { runner: (c, o) => leaky.run(c, o), env: SECRET_ENV });
  assert.equal(r.code, 1);
  for (const v of Object.values(SECRET_ENV)) assert.ok(!r.raw.includes(v));
  assert.ok(!/csecret|cid-test/.test(r.raw));
  assert.match(r.json.error, /\[redacted\]/);
  assert.equal(r.json.secrets.GOOGLE_CLIENT_ID, "failed");
});

// A server set up with the Deploy button has SETUP_CODE as its only secret; its TOKEN_KEY is sealed inside the server.
test("secrets puts nothing on a server set up in the browser, so its token key is not replaced", async () => {
  for (const env of [SECRET_ENV, { ...SECRET_ENV, TOKEN_KEY: genKey() }, {}]) {
    const runner = makeRunner({ existing: ["SETUP_CODE"] });
    const r = await call(["secrets"], { runner, env });
    assert.equal(r.code, 1);
    assert.deepEqual(runner.puts, []);
    assert.match(r.json.error, /set up in the browser.*kept on the server/);
    assert.match(r.json.next_action, /sync your GitHub copy/);
    assert.match(r.json.next_action, /secrets --rotate-token-key.*linked again.*app secrets.*webhook/);
    // Without them that command stops at once, as the server holds none of these values as secrets.
    assert.match(r.json.next_action, /set GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, OWNER_EMAILS in the environment and run/);
  }
});

test("--rotate-token-key replaces the key of a browser setup and says accounts must be linked again", async () => {
  for (const env of [SECRET_ENV, { ...SECRET_ENV, TOKEN_KEY: genKey() }]) {
    const runner = makeRunner({ existing: ["SETUP_CODE"] });
    const r = await call(["secrets", "--rotate-token-key"], { runner, env });
    assert.equal(r.code, 0);
    assert.equal(r.json.secrets.TOKEN_KEY, "rotated");
    assert.match(r.json.next_action, /every linked account must be linked again/);
    assert.ok(names(runner).includes("TOKEN_KEY"));
  }
});

test("TOKEN_KEY is not reported as changed when it was not put", async () => {
  const all = ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"];
  const cases = [
    { existing: ["SETUP_CODE"], env: {}, key: "kept" }, // values missing
    { existing: ["SETUP_CODE"], env: SECRET_ENV, fail: ["secret put GOOGLE_CLIENT_ID"], key: "kept" },
    { existing: ["TOKEN_KEY"], env: {}, key: "kept" },
    { existing: all, env: SECRET_ENV, fail: ["secret put OWNER_EMAILS"], key: "kept" },
    { existing: [], env: SECRET_ENV, fail: ["secret put GOOGLE_CLIENT_ID"], key: "not set" },
    { existing: ["SETUP_CODE"], env: SECRET_ENV, fail: ["secret put TOKEN_KEY"], key: "failed" },
  ];
  for (const { existing, env, fail = [], key } of cases) {
    const runner = makeRunner({ deployed: true, existing, fail });
    const r = await call(["secrets", "--rotate-token-key"], { runner, env });
    assert.equal(r.code, 1);
    assert.equal(r.json.secrets.TOKEN_KEY, key, JSON.stringify({ existing, fail }));
  }
});

test("a failed put reports the names before it as put and those after it as not put", async () => {
  const runner = makeRunner({ existing: ["OWNER_EMAILS"], fail: ["secret put GOOGLE_CLIENT_SECRET"] });
  const r = await call(["secrets", "--rotate-token-key"], { runner, env: SECRET_ENV });
  assert.deepEqual(r.json.secrets, { GOOGLE_CLIENT_ID: "set", GOOGLE_CLIENT_SECRET: "failed", OWNER_EMAILS: "kept", TOKEN_KEY: "not set" });
});
