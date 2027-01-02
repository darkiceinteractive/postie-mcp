import { test } from "node:test";
import assert from "node:assert/strict";
import { openCommand } from "../lib/wizard.mjs";
import { call, makeRunner, fakeIo, fakeFetch, SECRET_ENV, WORKER_URL } from "./support.mjs";

const SECRET = SECRET_ENV.GOOGLE_CLIENT_SECRET;

// Answers in prompt order: deploy?, then per Google step (open? / Enter), values, verify, claude, open.
const googleStepAnswers = () => Array.from({ length: 6 }, () => ["n", ""]).flat();

test("first run: deploys, walks the Google steps, sets secrets, verifies, shows how to connect", async () => {
  const runner = makeRunner({ hasClaude: true });
  const io = fakeIo([
    "y", // deploy
    ...googleStepAnswers(),
    SECRET_ENV.GOOGLE_CLIENT_ID, SECRET, "Owner@Example.test",
    "y", // run claude mcp add
    "n", // open the account page
  ]);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 0, io.transcript);
  assert.equal(r.out, "");

  assert.ok(!io.transcript.includes(SECRET));
  assert.ok(!r.raw.includes(SECRET));
  for (const c of runner.calls) assert.ok(!c.cmd.join(" ").includes(SECRET));
  assert.equal(io.secretPrompts.length, 1);
  assert.match(io.secretPrompts[0], /hidden/);

  const t = io.transcript;
  for (const s of [`${WORKER_URL}/privacy`, `${WORKER_URL}/login/callback`, `${WORKER_URL}/google/callback`, "me.workers.dev", "In production",
    "External", `${WORKER_URL}/mcp`, `claude mcp add --transport http gmail-accounts ${WORKER_URL}/mcp`, "Setup complete"]) {
    assert.ok(t.includes(s), s);
  }
  assert.deepEqual(runner.puts.map((c) => c.cmd[3]).sort(), ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"]);
  assert.equal(runner.puts.find((c) => c.cmd[3] === "OWNER_EMAILS").input, "owner@example.test");
  assert.ok(runner.calls.some((c) => c.cmd[0] === "claude" && c.cmd[1] === "mcp" && c.cmd[2] === "add"));
  assert.equal(runner.wrangler("deploy")[0].mode, "tee");
});

test("the wizard deploy keeps stdin for wrangler's prompts (tee mode) and still finds the URL in the captured output", async () => {
  const runner = makeRunner({ existing: ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"] });
  const io = fakeIo(["y", "n", "n"]);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 0, io.transcript);
  const deploys = runner.wrangler("deploy");
  assert.equal(deploys.length, 1);
  assert.equal(deploys[0].mode, "tee");
  assert.equal(deploys[0].input, undefined);
  assert.ok(io.transcript.includes(`Your server is at ${WORKER_URL}`));
  assert.ok(!io.transcript.includes("Paste the Worker URL"));
});

test("an error printed after the wizard took typed values does not contain them", async () => {
  const inner = makeRunner();
  const typed = ["cid-typed-1234", "csecret-typed-5678"];
  const runner = async (cmd, o) => {
    if (cmd[1] === "secret" && cmd[2] === "put" && cmd[3] !== "TOKEN_KEY") throw new Error(`put failed for ${typed[1]} (client ${typed[0]})`);
    return inner(cmd, o);
  };
  const io = fakeIo(["y", ...googleStepAnswers(), typed[0], typed[1], "a@example.test"]);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 1);
  for (const v of typed) assert.ok(!r.raw.includes(v) && !io.transcript.includes(v), v);
  assert.match(r.err, /put failed for \[redacted\] \(client \[redacted\]\)/);
});

test("the wizard opens a console page only after being asked, and asks the browser opener once per yes", async () => {
  const runner = makeRunner();
  const answers = ["y", "y", "", ...Array.from({ length: 5 }, () => ["n", ""]).flat(), SECRET_ENV.GOOGLE_CLIENT_ID, SECRET, "a@example.test", "n"];
  const r = await call(["--areas", "mail"], { runner, io: fakeIo(answers) });
  assert.equal(r.code, 0);
  const opens = runner.calls.filter((c) => c.cmd[0] === "open");
  assert.equal(opens.length, 1);
  assert.match(opens[0].cmd[1], /^https:\/\/console\.cloud\.google\.com\//);
});

test("the opening line covers all three providers", async () => {
  const io = fakeIo(["n"]);
  await call(["--areas", "mail"], { runner: makeRunner(), io });
  const [banner] = io.transcript.split("\n");
  assert.match(banner, /set up your own MCP server for Google, Microsoft and Zoho accounts on Cloudflare$/);
});

test("declining the deploy changes nothing", async () => {
  const runner = makeRunner();
  const r = await call(["--areas", "mail"], { runner, io: fakeIo(["n"]) });
  assert.equal(r.code, 1);
  assert.equal(runner.wrangler("deploy").length, 0);
  assert.deepEqual(runner.puts, []);
});

test("not logged in: offers wrangler login and carries on after it", async () => {
  const runner = makeRunner({ loggedIn: false });
  const io = fakeIo(["y", "n"]);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 1);
  const login = runner.wrangler("login");
  assert.equal(login.length, 1);
  assert.equal(login[0].mode, "inherit");
  assert.equal(runner.wrangler("deploy").length, 0);
});

test("not logged in and login declined stops without deploying", async () => {
  const runner = makeRunner({ loggedIn: false });
  const r = await call(["--areas", "mail"], { runner, io: fakeIo(["n"]) });
  assert.equal(r.code, 1);
  assert.equal(runner.wrangler("login").length, 0);
  assert.equal(runner.wrangler("deploy").length, 0);
});

test("rerun on an existing deployment: Enter keeps secrets, TOKEN_KEY is never touched", async () => {
  const runner = makeRunner({ existing: ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"] });
  const io = fakeIo(["y", "n", "n"]); // deploy, do not change Google values, do not open the account page
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 0, io.transcript);
  assert.deepEqual(runner.puts, []);
  assert.equal(runner.wrangler("deploy").length, 1);
  assert.match(io.transcript, /TOKEN_KEY: kept/);
});

test("rerun where only the secret is replaced: Enter keeps the others, TOKEN_KEY untouched", async () => {
  const runner = makeRunner({ existing: ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"] });
  const answers = ["y", "y", ...googleStepAnswers(), "", "new-secret-9999", "", "n"];
  const io = fakeIo(answers);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 0, io.transcript);
  assert.deepEqual(runner.puts.map((c) => c.cmd[3]), ["GOOGLE_CLIENT_SECRET"]);
  assert.ok(!io.transcript.includes("new-secret-9999"));
});

test("invalid answers are re-asked without echoing them", async () => {
  const runner = makeRunner();
  const answers = ["y", ...googleStepAnswers(), SECRET_ENV.GOOGLE_CLIENT_ID, "bad secret", SECRET, "not-an-email", "a@example.test", "n"];
  const io = fakeIo(answers);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 0, io.transcript);
  assert.ok(!io.transcript.includes("bad secret"));
  assert.ok(!io.transcript.includes("not-an-email"));
  assert.match(io.transcript, /GOOGLE_CLIENT_SECRET contains/);
});

test("a failing verification stops the wizard and points at doctor", async () => {
  const runner = makeRunner();
  const answers = ["y", ...googleStepAnswers(), SECRET_ENV.GOOGLE_CLIENT_ID, SECRET, "a@example.test"];
  const io = fakeIo(answers);
  const r = await call(["--areas", "mail"], { runner, io, fetch: fakeFetch(WORKER_URL, "bad_mcp") });
  assert.equal(r.code, 1);
  assert.match(io.transcript, /doctor --url/);
  assert.ok(!io.transcript.includes("Setup complete"));
  assert.ok(!io.transcript.includes(SECRET));
});

test("setup is the same as no arguments", async () => {
  const r = await call(["setup"], { runner: makeRunner(), io: fakeIo(["n"]) });
  assert.equal(r.code, 1);
});

test("the browser command is built per platform, with no shell on Windows", () => {
  const url = "https://console.cloud.google.com/apis/credentials";
  assert.deepEqual(openCommand("darwin", url), ["open", url]);
  assert.deepEqual(openCommand("linux", url), ["xdg-open", url]);
  assert.deepEqual(openCommand("win32", url), ["rundll32", "url.dll,FileProtocolHandler", url]);
  assert.ok(!openCommand("win32", url).includes("cmd"));
});

test("a bare Enter does not deploy", async () => {
  const runner = makeRunner();
  const io = fakeIo([""]);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 1);
  assert.ok(io.prompts[0].includes("Deploy to gmail-accounts?"));
  assert.equal(runner.wrangler("deploy").length, 0);
  assert.deepEqual(io.events, []);
});

test("a bare Enter does not run claude mcp add, but does open a browser page", async () => {
  const runner = makeRunner({ hasClaude: true });
  const answers = ["y", "", "", ...Array.from({ length: 5 }, () => ["n", ""]).flat(), SECRET_ENV.GOOGLE_CLIENT_ID, SECRET, "a@example.test", "", ""];
  const io = fakeIo(answers);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 0, io.transcript);
  assert.ok(io.prompts.some((p) => /Run that command now\? \[y\/N\]/.test(p)));
  assert.ok(!runner.calls.some((c) => c.cmd[0] === "claude" && c.cmd[1] === "mcp"));
  const opens = runner.calls.filter((c) => c.cmd[0] === "open");
  assert.equal(opens.length, 2, "the Google page (first step) and the account page");
});

test("the terminal is handed over around wrangler login and the tee'd deploy, and taken back", async () => {
  const io = fakeIo(["y", "y", "n"]);
  const inner = makeRunner({ loggedIn: false });
  const runner = async (cmd, o) => {
    if (cmd[1] === "login" || cmd[1] === "deploy") io.events.push(`run:${cmd[1]}:${o.mode}`);
    return inner(cmd, o);
  };
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 1);
  assert.deepEqual(io.events.slice(0, 6), ["suspend", "run:login:inherit", "resume", "suspend", "run:deploy:tee", "resume"]);
});

test("the terminal is taken back even when the child throws", async () => {
  const io = fakeIo(["y"]);
  const runner = async (cmd) => {
    if (cmd[1] === "deploy") {
      io.events.push("run:deploy");
      throw new Error("spawn failed");
    }
    return makeRunner()(cmd);
  };
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 1);
  assert.match(r.err, /spawn failed/);
  assert.deepEqual(io.events, ["suspend", "run:deploy", "resume"]);
});

test("the wizard stops on a server set up in the browser before it deploys or asks for Google values", async () => {
  const runner = makeRunner({ existing: ["SETUP_CODE"] });
  const io = fakeIo([]);
  const r = await call(["--areas", "mail", "--name", "my-hub"], { runner, io });
  assert.equal(r.code, 1);
  assert.deepEqual(io.prompts, []);
  assert.equal(runner.wrangler("deploy").length, 0);
  assert.deepEqual(runner.puts, []);
  assert.match(io.transcript, /set up in the browser/);
  assert.match(io.transcript, /sync your GitHub copy/);
  assert.match(io.transcript, /npx mail-hub secrets --rotate-token-key --name my-hub/);
});

// The list before the deploy fails on a Worker that does not exist yet, so the check has to run again afterwards.
test("a browser setup only seen after the deploy stops the wizard before it asks for Google values", async () => {
  const inner = makeRunner({ existing: ["SETUP_CODE"] });
  let lists = 0;
  const runner = async (cmd, o) => (cmd[1] === "secret" && cmd[2] === "list" && !lists++ ? { code: 1, stdout: "", stderr: "Worker \"gmail-accounts\" not found." } : inner(cmd, o));
  const io = fakeIo(["y"]);
  const r = await call(["--areas", "mail"], { runner, io });
  assert.equal(r.code, 1);
  assert.equal(io.prompts.length, 1);
  assert.equal(inner.puts.length, 0);
  assert.match(io.transcript, /set up in the browser/);
});

test("a first list that fails for any reason but a missing Worker stops the wizard before it deploys", async () => {
  for (const opts of [{ fail: ["secret list"] }, { listOutput: "not json" }]) {
    const runner = makeRunner(opts);
    const io = fakeIo([]);
    const r = await call([], { runner, io });
    assert.equal(r.code, 1);
    assert.deepEqual(io.prompts, []);
    assert.equal(runner.wrangler("deploy").length, 0);
    assert.deepEqual(runner.puts, []);
    assert.match(io.transcript, /Nothing was deployed/);
    assert.match(io.transcript, opts.fail ? /boom/ : /could not read the output of `wrangler secret list`/);
    assert.match(io.transcript, /CLOUDFLARE_ACCOUNT_ID/);
  }
});

// Text that wrangler 4.171.0 prints when the token is refused: the reason, then the failure of its own follow-up check with two stack traces.
const REFUSED = [
  "\u001b[31m\u2718 \u001b[41;31m[\u001b[41;97mERROR\u001b[41;31m]\u001b[0m \u001b[1mA request to the Cloudflare API (/accounts/0000/workers/scripts/gmail-accounts/secrets) failed.\u001b[0m",
  "",
  "  Authentication error [code: 10000]",
  "",
  "",
  "\u001b[31m\u2718 \u001b[41;31m[\u001b[41;97mERROR\u001b[41;31m]\u001b[0m \u001b[1mA request to the Cloudflare API (/user/tokens/verify) failed.\u001b[0m",
  "",
  "  Authentication error [code: 10000]",
  "",
  "APIError: A request to the Cloudflare API (/user/tokens/verify) failed.",
  ...Array.from({ length: 9 }, (_, i) => `    at async step${i} (/home/me/node_modules/wrangler/wrangler-dist/cli.js:20845${i}:3)`),
  "\u{1fab5}  Logs were written to \"/home/me/.wrangler/logs/wrangler.log\"",
].join("\n");

test("a refused token is reported with wrangler's reason and no stack trace", async () => {
  const inner = makeRunner();
  const runner = async (cmd, o) => (cmd[1] === "secret" && cmd[2] === "list" ? { code: 1, stdout: "", stderr: REFUSED } : inner(cmd, o));
  const io = fakeIo([]);
  const r = await call([], { runner, io });
  assert.equal(r.code, 1);
  assert.ok(io.transcript.includes("could not list existing secrets: A request to the Cloudflare API (/accounts/0000/workers/scripts/gmail-accounts/secrets) failed. Authentication error [code: 10000]\n"), io.transcript);
  assert.ok(!/cli\.js|\u001b/.test(io.transcript), io.transcript);
});
