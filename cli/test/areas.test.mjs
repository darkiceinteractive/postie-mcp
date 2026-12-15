import { test } from "node:test";
import assert from "node:assert/strict";
import { call, fakeIo, makeRunner, PROJECT } from "./support.mjs";

const research = { ...PROJECT, pkg: { ...PROJECT.pkg, version: "0.3.0-alpha.1" }, workerName: "postie" };

test("selected setup guidance excludes unrelated mail grants for a spreadsheet installation", async () => {
  const r = await call(["google-steps", "--url", "https://x.me.workers.dev", "--areas", "sheets"], { project: research });
  assert.equal(r.code, 0);
  assert.deepEqual(r.json.scopes, ["openid", "email", "profile"]);
  assert.deepEqual(r.json.calendar_scopes, []);
  assert.match(JSON.stringify(r.json.steps), /spreadsheets.readonly/);
  assert.match(JSON.stringify(r.json.steps), /Google Drive/);
  assert.doesNotMatch(JSON.stringify(r.json), /gmail|auth\/contacts/i);
});

test("deploy plans selected areas and a separate research target", async () => {
  const runner = makeRunner();
  const plan = await call(["deploy", "--areas", "mail,calendar"], { runner, project: research });
  assert.equal(plan.code, 1);
  assert.match(plan.json.will_do.join(" "), /--name postie-research.*POSTIE_AREAS:mail,calendar/);
  assert.equal(runner.wrangler("deploy").length, 0);
  const unconfirmed = await call(["deploy", "--areas", "all", "--yes"], { runner, project: research });
  assert.equal(unconfirmed.code, 1);
  assert.equal(runner.wrangler("deploy").length, 0);
  const confirmed = await call(["deploy", "--areas", "all", "--yes", "--allow-replace"], { runner, project: research });
  assert.equal(confirmed.code, 0);
  assert.ok(runner.wrangler("deploy")[0].cmd.includes("POSTIE_AREAS:mail,calendar,files,contacts,tasks,docs,sheets,slides,chat"));
  assert.ok(runner.wrangler("deploy")[0].cmd.includes("postie-research"));
});

test("rejects invalid areas and the stable Worker name before invoking Wrangler", async () => {
  for (const args of [
    ["deploy", "--areas", "mail,bogus"], ["deploy", "--areas", "mail,mail"],
    ["deploy", "--name", "postie", "--yes", "--allow-replace"],
    ["secrets", "--name", "postie"], ["secrets", "--name", "POSTIE", "--rotate-token-key"],
    ["setup", "--name", "postie"],
  ]) {
    const runner = makeRunner();
    assert.equal((await call(args, { runner, project: research })).code, 2);
    assert.equal(runner.calls.length, 0);
  }
});

test("wizard defaults to mail and shows the exact replacement target", async () => {
  const io = fakeIo(["", "n"]);
  const runner = makeRunner();
  await call([], { io, runner, project: research });
  assert.match(io.transcript, /POSTIE_AREAS:mail/);
  assert.match(io.transcript, /replace an existing Worker.*postie-research/i);
  assert.match(io.transcript, /Selected areas: mail.*disable areas not selected/i);
  assert.equal(runner.wrangler("deploy").length, 0);
});

test("noninteractive deploy cannot choose a selection implicitly, even with replacement confirmed", async () => {
  for (const project of [PROJECT, research]) {
    const runner = makeRunner();
    const result = await call(["deploy", "--yes", "--allow-replace"], { runner, project });
    assert.equal(result.code, 1);
    assert.match(result.json.error, /--areas/);
    assert.equal(result.json.ran, false);
    assert.equal(runner.wrangler("deploy").length, 0);
    assert.doesNotMatch(result.json.will_do.join(" "), /POSTIE_AREAS:(mail|all)/);
  }
});

test("wizard confirms the complete selected set before an existing Worker can be replaced", async () => {
  const runner = makeRunner({ existing: ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"] });
  const io = fakeIo(["mail,calendar", "y", "n", "n"]);
  const result = await call([], { runner, io, project: research });
  assert.equal(result.code, 0, io.transcript);
  assert.match(io.transcript, /Selected areas: mail, calendar.*disable areas not selected/i);
  assert.ok(runner.wrangler("deploy")[0].cmd.includes("POSTIE_AREAS:mail,calendar"));
});
