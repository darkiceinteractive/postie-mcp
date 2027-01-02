import { test } from "node:test";
import assert from "node:assert/strict";
import { genKey } from "../lib/validate.mjs";
import { KV_WORDING } from "../lib/commands.mjs";
import { call, makeRunner, missingWorker, fakeIo, fakeFetch, INSTALLED, SECRET_ENV, WORKER_URL } from "./support.mjs";

test("check: all good", async () => {
  const r = await call(["check"]);
  assert.equal(r.code, 0);
  assert.equal(r.json.command, "check");
  assert.deepEqual(r.json.checks.map((c) => c.name), ["node", "wrangler", "wrangler_login"]);
  assert.ok(r.json.next_action);
});

test("check: not logged in names the fix", async () => {
  const r = await call(["check"], { runner: makeRunner({ loggedIn: false }) });
  assert.equal(r.code, 1);
  assert.match(r.json.next_action, /wrangler login/);
});

test("check: old node and missing wrangler", async () => {
  const r = await call(["check"], { runner: makeRunner({ fail: ["--version"] }) });
  assert.equal(r.code, 1);
  assert.deepEqual(r.json.checks.map((c) => c.name), ["node", "wrangler"]);
});

test("node below 22.12.0 is refused before anything runs, naming required and found", async () => {
  for (const nodeVersion of ["18.19.0", "20.11.1", "22.11.9", "22.1.0"]) {
    const runner = makeRunner();
    let r = await call(["check"], { nodeVersion, runner });
    assert.equal(r.code, 1, nodeVersion);
    assert.equal(r.json.ok, false);
    assert.ok(r.json.error.includes("22.12.0") && r.json.error.includes(nodeVersion), r.json.error);
    assert.equal(runner.calls.length, 0);
    r = await call([], { nodeVersion, runner, io: fakeIo([]) });
    assert.equal(r.code, 1);
    assert.ok(r.err.includes("22.12.0") && r.err.includes(nodeVersion));
    assert.equal(r.out, "");
    assert.equal(runner.calls.length, 0);
  }
  for (const nodeVersion of ["22.12.0", "22.13.1", "24.0.0"]) assert.equal((await call(["check"], { nodeVersion })).code, 0, nodeVersion);
});

test("login detection: whoami --json is trusted, and only the text match is used when the flag is rejected", async () => {
  let runner = makeRunner();
  let r = await call(["check"], { runner });
  assert.equal(r.code, 0);
  assert.deepEqual(runner.wrangler("whoami").map((c) => c.cmd.includes("--json")), [true]);

  runner = makeRunner({ loggedIn: false });
  r = await call(["check"], { runner });
  assert.equal(r.code, 1);
  assert.equal(r.json.checks.find((c) => c.name === "wrangler_login").ok, false);

  runner = makeRunner({ oldWrangler: true });
  r = await call(["check"], { runner });
  assert.equal(r.code, 0);
  assert.deepEqual(runner.wrangler("whoami").map((c) => c.cmd.includes("--json")), [true, false]);

  // Old wrangler, logged out: plain whoami exits 0 with a "not authenticated" text.
  runner = makeRunner({ oldWrangler: true, loggedIn: false });
  r = await call(["check"], { runner });
  assert.equal(r.code, 1);
  assert.match(r.json.next_action, /wrangler login/);
});

test("child processes get the environment without the secret inputs, and keep the rest", async () => {
  const env = { ...SECRET_ENV, TOKEN_KEY: genKey(), CLOUDFLARE_API_TOKEN: "fake-cf-token", CLOUDFLARE_ACCOUNT_ID: "fake-account", PATH: "/usr/bin" };
  const runner = makeRunner({ existing: ["TOKEN_KEY"] });
  const r = await call(["secrets", "--rotate-token-key"], { runner, env });
  assert.equal(r.code, 0, r.raw);
  assert.ok(runner.calls.length > 0);
  for (const c of runner.calls) {
    for (const n of ["GOOGLE_CLIENT_SECRET", "TOKEN_KEY", "GOOGLE_CLIENT_ID", "OWNER_EMAILS"]) assert.ok(!(n in c.env), `${n} in ${c.cmd.join(" ")}`);
    assert.equal(c.env.CLOUDFLARE_API_TOKEN, "fake-cf-token");
    assert.equal(c.env.PATH, "/usr/bin");
  }
  assert.ok("GOOGLE_CLIENT_SECRET" in env, "the caller's own environment object is not modified");
  const d = makeRunner();
  await call(["deploy", "--areas", "mail", "--yes"], { runner: d, env });
  assert.ok(d.calls.every((c) => !("GOOGLE_CLIENT_SECRET" in c.env)));
});

test("a stray secret typed as an argument is never echoed", async () => {
  const stray = "csecret-test-5678";
  for (const argv of [["verify", "--url", WORKER_URL, stray], [stray], ["check", stray], [`--client-secret=${stray}`], ["--client-secret", stray], ["check", `--${stray}`]]) {
    const r = await call(argv);
    assert.equal(r.code, 2, argv.join(" "));
    assert.ok(!r.raw.includes(stray), r.raw);
    assert.match(r.raw, /never accepted as arguments/);
  }
});

test("an unexpected error in a JSON command is one redacted JSON object on stdout, exit 1, no stack", async () => {
  const boom = async () => {
    throw new Error("wrangler exploded near csecret-test-5678");
  };
  for (const argv of [["deploy", "--areas", "mail", "--yes"], ["check"], ["secrets"]]) {
    const r = await call(argv, { runner: boom, env: SECRET_ENV });
    assert.equal(r.code, 1, argv.join(" "));
    assert.equal(r.err, "");
    assert.equal(r.json.ok, false);
    assert.equal(r.json.command, argv[0]);
    assert.ok(r.json.error && r.json.next_action);
    assert.ok(!r.raw.includes("csecret-test-5678"));
    assert.ok(!/\n\s+at /.test(r.out) && !r.out.includes("stack"), r.out);
    assert.equal(r.out.trim().split("\n").filter((l) => l === "{").length, 1);
  }
  const bad = await call(["secrets", "--stdin"], { stdin: "{", runner: boom });
  assert.equal(bad.json.ok, false);
});

test("google-steps: exact values for the URL", async () => {
  const r = await call(["google-steps", "--url", "https://x.me.workers.dev/"]);
  assert.equal(r.code, 0);
  assert.deepEqual(r.json.redirect_uris, ["https://x.me.workers.dev/login/callback", "https://x.me.workers.dev/google/callback"]);
  assert.equal(r.json.authorized_domain, "me.workers.dev");
  assert.equal(r.json.gcloud.can_create_consent_screen, false);
  assert.ok(r.json.human_only_steps.length > 0);
  assert.deepEqual(r.json.files_scopes, ["https://www.googleapis.com/auth/drive"]);
  const text = JSON.stringify(r.json);
  for (const s of ["In production", "External", "https://x.me.workers.dev/privacy", "Web application", "Branding"]) assert.ok(text.includes(s), s);
  assert.deepEqual(r.json.calendar_scopes, ["https://www.googleapis.com/auth/calendar.readonly", "https://www.googleapis.com/auth/calendar.events"]);
  assert.ok(text.includes("calendar-json.googleapis.com"));
  assert.ok(text.includes("Google Drive API"));
  assert.ok(text.includes("People API"));
  assert.ok(text.includes("auth/contacts.other.readonly"));
  assert.ok(text.includes("Tasks API"));
  assert.ok(text.includes("auth/tasks"));
});

test("microsoft-steps: exact values for the URL", async () => {
  const r = await call(["microsoft-steps", "--url", "https://x.me.workers.dev/"]);
  assert.equal(r.code, 0);
  assert.equal(r.json.redirect_uri, "https://x.me.workers.dev/microsoft/callback");
  for (const s of ["offline_access", "Mail.ReadWrite", "Mail.Send", "MailboxSettings.Read"]) assert.ok(r.json.scopes.includes(s), s);
  assert.deepEqual(r.json.optional_scopes, ["MailboxSettings.ReadWrite", "Contacts.ReadWrite", "People.Read", "Tasks.ReadWrite"]);
  assert.deepEqual(r.json.calendar_scopes, ["Calendars.Read", "Calendars.ReadWrite"]);
  assert.deepEqual(r.json.files_scopes, ["Files.ReadWrite"]);
  const text = JSON.stringify(r.json);
  for (const s of ["personal Microsoft accounts", "Web", "Certificates and secrets", "Value", "MICROSOFT_CLIENT_ID"]) assert.ok(text.includes(s), s);
  assert.equal((await call(["microsoft-steps", "--url", "http://example.com"])).code, 1);
});

test("zoho-steps: exact values for the URL", async () => {
  const r = await call(["zoho-steps", "--url", "https://x.me.workers.dev/"]);
  assert.equal(r.code, 0);
  assert.equal(r.json.redirect_uri, "https://x.me.workers.dev/zoho/callback");
  assert.equal(r.json.scopes.length, 8);
  for (const s of ["ZohoMail.accounts.READ", "ZohoMail.messages.CREATE", "ZohoMail.messages.DELETE"]) assert.ok(r.json.scopes.includes(s), s);
  assert.deepEqual(r.json.optional_scopes, []);
  assert.deepEqual(r.json.human_only_steps, r.json.steps.map((s) => s.n));
  const text = JSON.stringify(r.json);
  for (const s of ["Server-based Applications", "api-console.zoho.com", "https://x.me.workers.dev", "same OAuth credentials for all data centers", "ZOHO_CLIENT_ID"]) assert.ok(text.includes(s), s);
  assert.ok(!text.includes("accounts-server"));
  assert.equal((await call(["zoho-steps", "--url", "http://example.com"])).code, 1);
  assert.equal((await call(["zoho-steps"])).code, 2);
});

test("google-steps: bad URL is exit 1 with next_action", async () => {
  const r = await call(["google-steps", "--url", "http://example.com"]);
  assert.equal(r.code, 1);
  assert.equal(r.json.ok, false);
  assert.ok(r.json.next_action);
});

test("deploy without --yes prints the plan and runs nothing", async () => {
  const runner = makeRunner();
  const r = await call(["deploy", "--areas", "mail"], { runner });
  assert.equal(r.code, 1);
  assert.equal(r.json.ran, false);
  assert.ok(r.json.will_do.length);
  assert.equal(runner.calls.length, 0);
});

test("deploy --yes runs wrangler deploy in the project dir and returns the URL", async () => {
  const runner = makeRunner();
  const r = await call(["deploy", "--areas", "mail", "--yes"], { runner });
  assert.equal(r.code, 0);
  assert.equal(r.json.url, WORKER_URL);
  const d = runner.wrangler("deploy");
  assert.equal(d.length, 1);
  assert.equal(d[0].cwd, "/proj");
});

// What wrangler 4.171.0 prints when nobody is logged in.
const LOGGED_OUT = "\u2718 [ERROR] In a non-interactive environment, it's necessary to set a CLOUDFLARE_API_TOKEN environment variable for wrangler to work. Please go to https://developers.cloudflare.com/fundamentals/api/get-started/create-token/ for instructions on how to create an api token, and assign its value to CLOUDFLARE_API_TOKEN.\n\n";

test("deploy --yes runs without questions on a first install, where it sets only the key, and over a server the installer set up, where it touches no secret", async () => {
  const first = makeRunner();
  let r = await call(["deploy", "--areas", "mail", "--yes"], { runner: first });
  assert.equal(r.code, 0, r.raw);
  assert.equal(first.wrangler("deploy").length, 1);
  assert.deepEqual(first.puts.map((c) => c.cmd[3]), ["TOKEN_KEY"]);
  assert.deepEqual(r.json.done, ["wrangler deploy", "wrangler secret put TOKEN_KEY"]);

  for (const existing of [INSTALLED, ["SETUP_CODE", "TOKEN_KEY"], ["TOKEN_KEY"]]) {
    const again = makeRunner({ existing });
    r = await call(["deploy", "--areas", "mail", "--yes"], { runner: again });
    assert.equal(r.code, 0, r.raw);
    assert.equal(again.wrangler("deploy").length, 1);
    assert.equal(again.puts.length, 0);
  }
});

test("deploy --yes stops over a server that was set up in the browser", async () => {
  const runner = makeRunner({ existing: ["SETUP_CODE"] });
  const r = await call(["deploy", "--areas", "mail", "--yes"], { runner });
  assert.equal(r.code, 1);
  assert.equal(r.json.ok, false);
  assert.equal(r.json.ran, false);
  assert.match(r.json.error, /set up in the browser/);
  assert.match(r.json.next_action, /sync your GitHub copy/);
  assert.equal(runner.wrangler("deploy").length, 0);
});

test("deploy --yes stops when it cannot tell whether a server exists", async () => {
  const cases = [
    [{ code: 1, stdout: "", stderr: LOGGED_OUT }, /non-interactive environment/],
    [{ code: 1, stdout: "", stderr: "\u2718 [ERROR] internal error [code: 10001]" }, /internal error/],
    [{ code: 124, stdout: "", stderr: "wrangler: timed out after 600s" }, /timed out/],
    [{ code: 0, stdout: "not a list", stderr: "" }, /could not read the output/],
  ];
  for (const [answer, error] of cases) {
    const inner = makeRunner();
    const r = await call(["deploy", "--areas", "mail", "--yes"], { runner: async (cmd, o) => (cmd[1] === "secret" ? answer : inner(cmd, o)) });
    assert.equal(r.code, 1);
    assert.equal(r.json.ran, false);
    assert.match(r.json.error, /^Nothing was deployed/);
    assert.match(r.json.error, error);
    assert.ok(r.json.next_action);
    assert.equal(inner.wrangler("deploy").length, 0);
  }
});

test("secrets when nobody is logged in shows wrangler's whole message", async () => {
  const r = await call(["secrets"], { env: SECRET_ENV, runner: async (cmd) => (cmd[1] === "secret" ? { code: 1, stdout: "", stderr: LOGGED_OUT } : { code: 0, stdout: "", stderr: "" }) });
  assert.equal(r.code, 1);
  assert.match(r.json.error, /^could not list existing secrets: In a non-interactive environment, .*https:\/\/developers\.cloudflare\.com\/fundamentals\/.*CLOUDFLARE_API_TOKEN\.$/);
});

test("deploy failure names the next action and redacts secrets", async () => {
  const leaky = async (cmd) => (cmd[1] === "deploy" ? { code: 1, stdout: "", stderr: "auth failed for csecret-test-5678" } : cmd[1] === "secret" ? missingWorker() : { code: 0, stdout: "", stderr: "" });
  const r = await call(["deploy", "--areas", "mail", "--yes"], { runner: leaky, env: SECRET_ENV });
  assert.equal(r.code, 1);
  assert.ok(!r.raw.includes("csecret-test-5678"));
  assert.match(r.json.error, /\[redacted\]/);
  assert.ok(r.json.next_action);
});

test("--name reaches deploy, secret list and secret put, and no other call is renamed", async () => {
  const runner = makeRunner();
  await call(["deploy", "--areas", "mail", "--yes", "--name", "my-hub"], { runner });
  await call(["secrets", "--name", "my-hub"], { runner, env: SECRET_ENV });
  await call(["check", "--name", "my-hub"], { runner });
  const named = runner.calls.filter((c) => ["deploy", "secret"].includes(c.cmd[1]));
  assert.ok(named.length >= 1 + 1 + 4);
  for (const c of named) {
    const i = c.cmd.indexOf("--name");
    assert.ok(i > 0 && c.cmd[i + 1] === "my-hub", c.cmd.join(" "));
  }
  for (const sub of ["secret list", "secret put"]) assert.ok(named.some((c) => c.cmd.slice(1, 3).join(" ") === sub));
  for (const c of runner.calls.filter((x) => !["deploy", "secret"].includes(x.cmd[1]))) assert.ok(!c.cmd.includes("--name"));
});

test("without --name no --name is passed", async () => {
  const runner = makeRunner();
  await call(["deploy", "--areas", "mail", "--yes"], { runner });
  assert.ok(runner.calls.every((c) => !c.cmd.includes("--name")));
});

test("verify passes against a healthy server and sends a User-Agent and a timeout signal", async () => {
  const seen = [];
  const r = await call(["verify", "--url", WORKER_URL], { fetch: fakeFetch(WORKER_URL, "good", seen) });
  assert.equal(r.code, 0);
  assert.equal(r.json.checks.length, 5);
  assert.ok(r.json.checks.every((c) => c.ok));
  assert.equal(seen.length, 4);
  for (const s of seen) {
    assert.match(s.init.headers["User-Agent"], /^mail-hub-setup\/1\.2\.3$/);
    assert.ok(s.init.signal instanceof AbortSignal);
    assert.equal(s.init.redirect, "manual");
  }
});

test("verify failure modes", async () => {
  const failing = async (mode) => (await call(["verify", "--url", WORKER_URL], { fetch: fakeFetch(WORKER_URL, mode) }));
  let r = await failing("wrong_origin");
  assert.equal(r.code, 1);
  assert.deepEqual(r.json.checks.filter((c) => !c.ok).map((c) => c.name), ["resource_metadata_origin"]);
  r = await failing("bad_mcp");
  assert.deepEqual(r.json.checks.filter((c) => !c.ok).map((c) => c.name), ["mcp_unauthenticated_401", "resource_metadata_origin"]);
  assert.match(r.json.next_action, /401/);
  r = await failing("no_metadata");
  const origin = r.json.checks.find((c) => c.name === "resource_metadata_origin");
  assert.equal(origin.ok, false, "a challenge without resource_metadata fails the origin check");
  assert.match(origin.fix, /no resource_metadata/);
  r = await failing("bad_meta");
  assert.equal(r.json.checks.filter((c) => !c.ok).length, 2);
  r = await failing("unreachable");
  assert.equal(r.code, 1);
  assert.match(r.json.next_action, /Could not reach/);
  assert.match(r.json.next_action, /ECONNREFUSED/);
  r = await failing("timeout");
  assert.match(r.json.next_action, /timed out/);
});

test("doctor reports the first broken step", async () => {
  let r = await call(["doctor", "--url", WORKER_URL], { runner: makeRunner({ loggedIn: false }), fetch: fakeFetch(WORKER_URL, "bad_mcp") });
  assert.equal(r.code, 1);
  assert.equal(r.json.first_broken, "check:wrangler_login");
  assert.equal(r.json.installer_version, "1.2.3");
  r = await call(["doctor", "--url", WORKER_URL]);
  assert.equal(r.code, 0);
  assert.equal(r.json.first_broken, null);
});

test("doctor prints the installer's version and says where to find the server's", async () => {
  const { json } = await call(["doctor", "--url", WORKER_URL]);
  assert.equal(json.installer_version, "1.2.3");
  assert.equal(json.compare_version, `This is the version of the installer, not of the server. To see what the server runs, sign in at ${WORKER_URL}/ and look at the bottom of the page, or ask for postie_status. Postie 0.3.0 and earlier do not show the server version here. If the server is older than the installer, update it the way it was set up`);
});

test("connect uses the worker name and the /mcp URL", async () => {
  let r = await call(["connect", "--url", WORKER_URL]);
  assert.equal(r.code, 0);
  assert.equal(r.json.mcp_url, `${WORKER_URL}/mcp`);
  assert.equal(r.json.claude_code, `claude mcp add --transport http gmail-accounts ${WORKER_URL}/mcp`);
  const steps = r.json.claude_ai.join(" ");
  assert.ok(steps.includes("Customize, Connectors, Add, Add custom connector"));
  assert.ok(steps.includes(`${WORKER_URL}/mcp`));
  assert.match(steps, /Continue, then Add, then Connect/);
  assert.match(steps, /OWNER_EMAILS/);
  assert.ok(!/blank/i.test(steps), "no client ID / secret blank instruction");
  assert.equal(r.json.claude_code_then, "run /mcp and authenticate");
  assert.equal(r.json.codex.command, `codex mcp add gmail-accounts --url ${WORKER_URL}/mcp`);
  assert.equal(r.json.codex.login, "codex mcp login gmail-accounts");
  assert.ok(!("verified" in r.json.codex), "no unverified claim about Codex");
  r = await call(["connect", "--url", WORKER_URL, "--name", "my-hub"]);
  assert.equal(r.json.claude_code, `claude mcp add --transport http my-hub ${WORKER_URL}/mcp`);
});

test("--name is validated: no leading hyphen, whitespace or odd characters", async () => {
  for (const name of ["-x", "--x", "a b", "a;b", "a/b", "", "x".repeat(64)]) {
    for (const argv of [["check", `--name=${name}`], ["check", "--name", name]]) {
      const r = await call(argv);
      assert.equal(r.code, 2, JSON.stringify(argv));
      assert.equal(r.err, "");
      assert.equal(r.json.ok, false);
    }
  }
  for (const name of ["my-hub", "my_hub", "Hub1", "_x"]) assert.equal((await call(["check", "--name", name])).code, 0, name);
});

test("usage errors exit 2: a JSON command prints exactly one JSON object on stdout, anything else text on stderr", async () => {
  for (const argv of [["verify"], ["connect"], ["deploy", "--bogus"], ["check", "--yes"], ["secrets", "--url", "https://a.example.test"],
    ["check", "extra"], ["check", "--name", "bad name!"], ["deploy", "--name"], ["--name", "x", "verify"]]) {
    const r = await call(argv);
    const command = argv.find((a) => ["verify", "connect", "deploy", "check", "secrets"].includes(a));
    assert.equal(r.code, 2, argv.join(" "));
    assert.equal(r.err, "", argv.join(" "));
    assert.equal(r.json.command, command);
    assert.equal(r.json.ok, false);
    assert.ok(r.json.error && r.json.next_action);
    assert.equal(r.out.trim().split("\n").filter((l) => l === "{").length, 1);
  }
  for (const argv of [["bogus"], ["--bogus"], ["setup", "--bogus"]]) {
    const r = await call(argv);
    assert.equal(r.code, 2, argv.join(" "));
    assert.equal(r.out, "");
    assert.match(r.err, /--help/);
  }
});

test("--help on a JSON command is one JSON object with the help text; top-level --help and --version stay plain text", async () => {
  for (const command of ["check", "deploy", "google-steps", "microsoft-steps", "zoho-steps", "secrets", "verify", "doctor", "connect"]) {
    const r = await call([command, "--help"]);
    assert.equal(r.code, 0, command);
    assert.deepEqual([r.json.command, r.json.ok], [command, true]);
    assert.match(r.json.help, /mail-hub/);
    assert.equal(r.err, "");
  }
  const v = await call(["check", "--version"]);
  assert.deepEqual([v.json.command, v.json.ok, v.json.version], ["check", true, "1.2.3"]);
  for (const argv of [["--help"], ["setup", "--help"], ["nope", "--help"]]) {
    const r = await call(argv);
    assert.equal(r.code, 0);
    assert.equal(r.json, null, argv.join(" "));
    assert.match(r.out, /Usage:/);
  }
  assert.match((await call(["--help"])).out, /usage errors and --help too/);
});

test("deploy plan and deploy failure hint carry the same KV namespace wording", async () => {
  const plan = await call(["deploy"]);
  assert.ok(plan.json.will_do.includes(KV_WORDING));
  assert.match(KV_WORDING, /creates the OAUTH_KV KV namespace itself/);
  assert.match(KV_WORDING, /re-run deploy/);
  assert.match(KV_WORDING, /wrangler kv namespace create OAUTH_KV/);
  const failing = async (cmd) => (cmd[1] === "deploy" ? { code: 1, stdout: "", stderr: "binding OAUTH_KV failed" } : cmd[1] === "secret" ? missingWorker() : { code: 0, stdout: "", stderr: "" });
  const r = await call(["deploy", "--areas", "mail", "--yes"], { runner: failing });
  assert.equal(r.code, 1);
  assert.ok(r.json.next_action.includes(KV_WORDING));
});

test("deploy --yes is not blocked by invalid values meant for the secrets step, which are still redacted", async () => {
  const env = { GOOGLE_CLIENT_SECRET: "bad secret\nvalue-777", OWNER_EMAILS: "not-an-email", TOKEN_KEY: "short" };
  let r = await call(["deploy", "--areas", "mail", "--yes"], { env, runner: makeRunner({ existing: INSTALLED }) });
  assert.equal(r.code, 0, r.raw);
  assert.equal(r.json.url, WORKER_URL);
  const leaky = async (cmd) => (cmd[1] === "deploy" ? { code: 1, stdout: "", stderr: "failed with bad secret\nvalue-777 and short" } : { code: 0, stdout: "", stderr: "" });
  r = await call(["deploy", "--areas", "mail", "--yes"], { env, runner: leaky });
  assert.equal(r.code, 1);
  assert.ok(!r.raw.includes("value-777") && !r.raw.includes("short"), r.raw);
});

test("a missing wrangler tells the person to reinstall the package or npm install in a clone", async () => {
  const r = await call(["check"], { runner: makeRunner({ fail: ["--version"] }) });
  assert.equal(r.code, 1);
  assert.match(r.json.next_action, /npx mail-hub@latest/);
  assert.match(r.json.next_action, /npm install/);
  assert.ok(!r.json.next_action.includes("-g"));
});

test("no secret value flags exist", async () => {
  const r = await call(["--help"]);
  assert.equal(r.code, 0);
  for (const n of ["client-id", "client-secret", "token-key", "owner-emails"]) assert.ok(!r.out.includes(`--${n}`), n);
  assert.match(r.out, /mail-hub/);
});

test("--version prints the package version", async () => {
  const r = await call(["--version"]);
  assert.equal(r.code, 0);
  assert.equal(r.out, "1.2.3\n");
});
