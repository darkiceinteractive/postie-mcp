import { test } from "node:test";
import assert from "node:assert/strict";
import { genKey } from "../lib/validate.mjs";
import { call, makeRunner, missingWorker, fakeIo, INSTALLED, SECRET_ENV, WORKER_URL } from "./support.mjs";

// The secrets of Workers that exist but may keep their key on the server: none at all, the Google values alone, and one the installer does not set.
const UNCLEAR = [[], ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS"], ["MICROSOFT_CLIENT_ID"]];
const DEPLOY = ["deploy", "--areas", "mail", "--yes"];
const putNames = (runner) => runner.puts.map((c) => c.cmd[3]);

function assertUntouched(runner, output, env = {}) {
  assert.equal(runner.wrangler("deploy").length, 0);
  assert.deepEqual(runner.puts, []);
  assert.ok(runner.wrangler("secret").every((c) => c.cmd[2] === "list"));
  assert.match(output, /already exists, but its secrets do not show how it was set up/);
  assert.match(output, /sync your GitHub copy/);
  assert.match(output, /type Secret/);
  assert.match(output, /secrets --rotate-token-key.*linked again/);
  for (const v of Object.values(env)) assert.ok(!output.includes(v));
}

test("guided setup stops before any change on an existing Worker whose setup is unclear", async () => {
  for (const existing of UNCLEAR) {
    const runner = makeRunner({ deployed: true, existing });
    const io = fakeIo([]);
    const r = await call(["--areas", "mail", "--name", "my-hub"], { runner, io, env: SECRET_ENV });
    assert.equal(r.code, 1);
    assert.deepEqual(io.prompts, []);
    assertUntouched(runner, io.transcript + r.raw, SECRET_ENV);
    assert.match(io.transcript, /npx mail-hub secrets --rotate-token-key --name my-hub/);
    assert.ok(runner.wrangler("secret").every((c) => c.cmd.join(" ").endsWith("--name my-hub")));
  }
});

test("deploy --yes stops before any change on an existing Worker whose setup is unclear", async () => {
  for (const existing of UNCLEAR) {
    for (const name of [[], ["--name", "my-hub"]]) {
      const env = { ...SECRET_ENV, TOKEN_KEY: genKey() };
      const runner = makeRunner({ deployed: true, existing });
      const r = await call([...DEPLOY, ...name], { runner, env });
      assert.equal(r.code, 1);
      assert.deepEqual([r.json.ok, r.json.ran], [false, false]);
      assertUntouched(runner, r.raw, env);
      assert.equal(r.json.next_action.includes("--name my-hub"), name.length > 0);
    }
  }
});

test("secrets stops before any change on an existing Worker whose setup is unclear", async () => {
  for (const existing of UNCLEAR) {
    for (const env of [SECRET_ENV, { ...SECRET_ENV, TOKEN_KEY: genKey() }, {}]) {
      const runner = makeRunner({ deployed: true, existing });
      const r = await call(["secrets", "--name", "my-hub"], { runner, env });
      assert.equal(r.code, 1);
      assertUntouched(runner, r.raw, env);
    }
  }
});

test("--rotate-token-key sets a key on a Worker whose setup is unclear, and the installer knows that Worker from then on", async () => {
  for (const existing of UNCLEAR) {
    const runner = makeRunner({ deployed: true, existing });
    let r = await call(["secrets", "--rotate-token-key"], { runner, env: SECRET_ENV });
    assert.equal(r.code, 0, r.raw);
    assert.equal(r.json.secrets.TOKEN_KEY, "rotated");
    assert.match(r.json.next_action, /every linked account must be linked again/);
    assert.ok(putNames(runner).includes("TOKEN_KEY"));
    r = await call(DEPLOY, { runner });
    assert.equal(r.code, 0, r.raw);
  }
});

test("a new name installs with deploy then secrets, and keeps the key that deploy set", async () => {
  const runner = makeRunner();
  let r = await call([...DEPLOY, "--name", "my-hub"], { runner });
  assert.equal(r.code, 0, r.raw);
  assert.deepEqual(putNames(runner), ["TOKEN_KEY"]);
  const key = runner.puts[0].input;
  assert.equal(Buffer.from(key, "base64").length, 32);
  assert.ok(!r.raw.includes(key) && runner.calls.every((c) => !c.cmd.join(" ").includes(key)));
  r = await call(["secrets", "--name", "my-hub"], { runner, env: SECRET_ENV });
  assert.equal(r.code, 0, r.raw);
  assert.equal(r.json.secrets.TOKEN_KEY, "kept");
  assert.deepEqual(putNames(runner).sort(), INSTALLED);
  assert.ok(runner.wrangler("secret").every((c) => c.cmd.join(" ").endsWith("--name my-hub")));
});

test("the deploy plan says that a new Worker gets a TOKEN_KEY", async () => {
  const r = await call(["deploy", "--areas", "mail"]);
  assert.ok(r.json.will_do.some((l) => /new Worker.*TOKEN_KEY/.test(l)));
});

test("guided setup that was left after the deploy, even before the address was known, can be run again", async () => {
  const runner = makeRunner({ deployOutput: "Deployed\n" });
  await call(["--areas", "mail"], { runner, io: fakeIo(["y"]) });
  assert.deepEqual(putNames(runner), ["TOKEN_KEY"]);
  const io = fakeIo(["y", WORKER_URL, ...Array.from({ length: 6 }, () => ["n", ""]).flat(), ...Object.values(SECRET_ENV), "n"]);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 0, io.transcript);
  assert.match(io.transcript, /TOKEN_KEY: kept/);
  assert.deepEqual(putNames(runner).sort(), INSTALLED);
});

test("a first deploy that fails after the Worker was created can be run again", async () => {
  const failsOnce = () => {
    const inner = makeRunner();
    let deploys = 0;
    const run = async (cmd, o) => {
      const r = await inner(cmd, o);
      return cmd[1] === "deploy" && !deploys++ ? { code: 1, stdout: "", stderr: "could not add the route" } : r;
    };
    return { inner, run };
  };
  let { inner, run } = failsOnce();
  let r = await call(DEPLOY, { runner: run });
  assert.equal(r.code, 1);
  assert.match(r.json.error, /could not add the route/);
  assert.deepEqual(r.json.done, ["wrangler secret put TOKEN_KEY"]);
  assert.deepEqual(putNames(inner), ["TOKEN_KEY"]);
  r = await call(DEPLOY, { runner: run });
  assert.equal(r.code, 0, r.raw);
  assert.deepEqual(putNames(inner), ["TOKEN_KEY"]);

  ({ inner, run } = failsOnce());
  await call(["--areas", "mail"], { runner: run, io: fakeIo(["y"]) });
  assert.deepEqual(putNames(inner), ["TOKEN_KEY"]);
  const io = fakeIo(["y", ...Array.from({ length: 6 }, () => ["n", ""]).flat(), ...Object.values(SECRET_ENV), "n"]);
  r = await call(["--areas", "mail"], { runner: run, io });
  assert.equal(r.code, 0, io.transcript);
});

test("a first deploy that fails, and then cannot store the first key, says how to finish without the key", async () => {
  let key;
  const failing = () => {
    const inner = makeRunner();
    return async (cmd, o) => {
      if (cmd[2] === "put") {
        key = o.input;
        return { code: 1, stdout: "", stderr: `could not store ${key}` };
      }
      const r = await inner(cmd, o);
      return cmd[1] === "deploy" ? { code: 1, stdout: "", stderr: "could not add the route" } : r;
    };
  };
  const r = await call(DEPLOY, { runner: failing() });
  assert.equal(r.code, 1);
  assert.match(r.json.error, /could not add the route/);
  // The key comes first, as another deploy is refused until the Worker has one.
  assert.match(r.json.next_action, /^The Worker was created, but[^]*secrets --rotate-token-key[^]*re-run deploy --yes/);
  assert.ok(!r.raw.includes(key));

  const io = fakeIo(["y"]);
  await call(["--areas", "mail"], { runner: failing(), io });
  assert.match(io.transcript, /secrets --rotate-token-key[^]*run setup again/);
  assert.ok(!io.transcript.includes(key));

  // Nothing to say about a key when the Worker was not created.
  const none = makeRunner({ fail: ["deploy"] });
  assert.doesNotMatch((await call(DEPLOY, { runner: none })).json.next_action, /rotate|TOKEN_KEY/);
});

test("when the secrets cannot be read after a first deploy, nobody is told that the Worker was created or that nothing is lost", async () => {
  for (const fail of [[], ["deploy"]]) {
    const offline = () => {
      const inner = makeRunner({ fail });
      let lists = 0;
      return { inner, run: async (cmd, o) => (cmd[1] === "secret" && cmd[2] === "list" && lists++ ? { code: 1, stdout: "", stderr: "fetch failed" } : inner(cmd, o)) };
    };
    let { inner, run } = offline();
    const r = await call(DEPLOY, { runner: run });
    assert.equal(r.code, 1);
    assert.deepEqual(putNames(inner), []);
    assert.match(r.raw, /could not check [^]*TOKEN_KEY[^]*fetch failed/);
    assert.doesNotMatch(r.raw, /was created|nothing is lost|rotate/);

    ({ inner, run } = offline());
    const io = fakeIo(["y"]);
    await call(["--areas", "mail"], { runner: run, io });
    assert.deepEqual(putNames(inner), []);
    assert.match(io.transcript, /could not check [^]*TOKEN_KEY[^]*fetch failed/);
    assert.doesNotMatch(io.transcript, /was created|nothing is lost|rotate/);
  }
});

test("deploy on a new name uses a TOKEN_KEY from the environment, and stops before the deploy when it is not a key", async () => {
  const key = genKey();
  let runner = makeRunner();
  let r = await call(DEPLOY, { runner, env: { TOKEN_KEY: key } });
  assert.equal(r.code, 0, r.raw);
  assert.equal(runner.puts[0].input, key);
  assert.ok(!r.raw.includes(key));

  runner = makeRunner();
  r = await call(DEPLOY, { runner, env: { TOKEN_KEY: "short-777" } });
  assert.equal(r.code, 1);
  assert.match(r.json.error, /TOKEN_KEY must be base64/);
  assert.ok(!r.raw.includes("short-777"));
  assert.equal(runner.wrangler("deploy").length, 0);
});

test("a first key that cannot be set is reported with the way to finish, without the key", async () => {
  let key;
  const failing = () => {
    const inner = makeRunner();
    return async (cmd, o) => {
      if (cmd[2] !== "put") return inner(cmd, o);
      key = o.input;
      return { code: 1, stdout: "", stderr: `could not store ${key}` };
    };
  };
  let r = await call(DEPLOY, { runner: failing() });
  assert.equal(r.code, 1);
  assert.deepEqual(r.json.done, ["wrangler deploy"]);
  assert.match(r.json.error, /could not store \[redacted\]/);
  assert.match(r.json.next_action, /secrets --rotate-token-key/);
  assert.ok(!r.raw.includes(key));

  const io = fakeIo(["y"]);
  r = await call(["--areas", "mail"], { runner: failing(), io });
  assert.equal(r.code, 1);
  assert.equal(io.prompts.length, 1);
  assert.match(io.transcript, /could not store \[redacted\]/);
  assert.match(io.transcript, /secrets --rotate-token-key/);
  assert.ok(!io.transcript.includes(key));
});

// The list before the deploy can miss a Worker that is there, so the secrets are read again before the first key is set.
test("deploy sets no key when the Worker turns out to have been set up already", async () => {
  for (const existing of [["SETUP_CODE"], ["GOOGLE_CLIENT_ID"], INSTALLED]) {
    const inner = makeRunner({ existing });
    let lists = 0;
    const r = await call(DEPLOY, { runner: async (cmd, o) => (cmd[2] === "list" && !lists++ ? missingWorker() : inner(cmd, o)) });
    assert.deepEqual(inner.puts, []);
    assert.equal(r.code, existing === INSTALLED ? 0 : 1);
  }
});

test("a failed deploy to a Worker that turns out to have been set up already does not say to deploy again, which would be refused", async () => {
  const late = () => {
    const inner = makeRunner({ existing: ["SETUP_CODE"], fail: ["deploy"] });
    let lists = 0;
    return { inner, run: async (cmd, o) => (cmd[2] === "list" && !lists++ ? missingWorker() : inner(cmd, o)) };
  };
  let { inner, run } = late();
  const r = await call(DEPLOY, { runner: run });
  assert.deepEqual(inner.puts, []);
  assert.match(r.json.next_action, /set up in the browser[^]*sync your GitHub copy/);
  assert.doesNotMatch(r.json.next_action, /deploy --yes/);

  ({ inner, run } = late());
  const io = fakeIo(["y"]);
  await call(["--areas", "mail"], { runner: run, io });
  assert.deepEqual(inner.puts, []);
  assert.match(io.transcript, /set up in the browser[^]*sync your GitHub copy/);
  assert.doesNotMatch(io.transcript, /run setup again/);
});
