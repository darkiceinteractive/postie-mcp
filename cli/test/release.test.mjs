import assert from "node:assert/strict";
import test from "node:test";
import { verifyStableRelease } from "../../scripts/stable-release.mjs";

const head = "a".repeat(40);
const other = "b".repeat(40);
const pkg = { name: "postie-mcp", version: "0.2.2" };
const event = {
  GITHUB_REPOSITORY: "darkiceinteractive/postie-mcp",
  POSTIE_RELEASE_OWNER_ID: "123", GITHUB_ACTOR_ID: "123",
  GITHUB_ACTOR: "owner", GITHUB_TRIGGERING_ACTOR: "owner",
  TAG: "v0.2.2", PRERELEASE: "false", GITHUB_SHA: head, GITHUB_REF: "refs/tags/v0.2.2",
};

test("stable release verifies the checkout, release tag and main history", () => {
  const calls = [];
  verifyStableRelease(pkg, event, (...args) => { calls.push(args); return head; });
  assert.deepEqual(calls, [
    ["rev-parse", "--verify", "--end-of-options", "HEAD^{commit}"],
    ["rev-parse", "--verify", "--end-of-options", "refs/tags/v0.2.2^{commit}"],
    ["merge-base", "--is-ancestor", head, "refs/remotes/origin/main"],
  ]);
});

test("stable release refuses a fork, missing owner, different actor or third-party rerun", () => {
  for (const change of [
    { GITHUB_REPOSITORY: "other/postie-mcp" }, { POSTIE_RELEASE_OWNER_ID: "" },
    { GITHUB_ACTOR_ID: "456" }, { GITHUB_TRIGGERING_ACTOR: "other" },
  ]) assert.throws(() => verifyStableRelease(pkg, { ...event, ...change }, () => head), /owner/);
});

test("stable release refuses prereleases, invalid versions and package mismatches", () => {
  for (const version of ["0.3.0-alpha.1", "0.2.2-rc.1", "0.2.2+build", "0.02.2", "0.2"]) {
    const tag = "v" + version;
    const env = { ...event, TAG: tag, GITHUB_REF: "refs/tags/" + tag };
    assert.throws(() => verifyStableRelease({ ...pkg, version }, env, () => head), /stable Postie/);
  }
  for (const change of [{ PRERELEASE: "true" }, { PRERELEASE: undefined }, { TAG: "v0.2.1" }]) {
    assert.throws(() => verifyStableRelease(pkg, { ...event, ...change }, () => head), /stable Postie/);
  }
  assert.throws(() => verifyStableRelease({ ...pkg, name: "other" }, event, () => head), /stable Postie/);
});

test("stable release refuses a moved tag, stale event or branch reference", () => {
  const moved = (...args) => args.at(-1).startsWith("refs/tags/") ? other : head;
  assert.throws(() => verifyStableRelease(pkg, event, moved), /must agree/);
  for (const change of [{ GITHUB_REF: "refs/heads/main" }, { GITHUB_SHA: other }]) {
    assert.throws(() => verifyStableRelease(pkg, { ...event, ...change }, () => head), /must agree/);
  }
});

test("stable release refuses a commit outside main", () => {
  const offMain = cmd => {
    if (cmd === "merge-base") throw new Error("outside main");
    return head;
  };
  assert.throws(() => verifyStableRelease(pkg, event, offMain), /outside main/);
});
