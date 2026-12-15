import assert from "node:assert/strict";
import test from "node:test";
import { releaseChannel, verifiedChannel } from "../../scripts/release-channel.mjs";

const pkg = version => ({ name: "postie-mcp", version });
const head = "a".repeat(40);
const other = "b".repeat(40);
const event = (version, prerelease) => ({
  GITHUB_SHA: head, TAG: "v" + version, GITHUB_REF: "refs/tags/v" + version, PRERELEASE: prerelease,
});
const alpha = { ...event("0.3.0-alpha.1", "true"), POSTIE_ALPHA_1_SHA: head };
const alphaPkg = pkg("0.3.0-alpha.1");

test("a numbered GitHub alpha is staged on the alpha channel", () => {
  const refs = [];
  const git = (...args) => {
    assert.equal(args[0], "rev-parse");
    refs.push(args.at(-1));
    return head;
  };
  assert.equal(verifiedChannel(alphaPkg, alpha, git), "alpha");
  assert.deepEqual(refs, ["HEAD^{commit}", "refs/tags/v0.3.0-alpha.1^{commit}", "refs/remotes/origin/release/0.3.0-alpha.1^{commit}"]);
  for (const pin of ["", undefined, other]) {
    assert.throws(() => verifiedChannel(alphaPkg, { ...alpha, POSTIE_ALPHA_1_SHA: pin }, git), /approved commit/);
  }
  const moved = (...args) => args.at(-1).startsWith("refs/remotes/") ? other : head;
  assert.throws(() => verifiedChannel(alphaPkg, alpha, moved), /branch tip/);
  const next = { ...event("0.3.0-alpha.2", "true"), POSTIE_ALPHA_1_SHA: head };
  assert.throws(() => verifiedChannel(pkg("0.3.0-alpha.2"), next, git), /approved commit/);
});

test("a matching stable release retains the stable channel", () => {
  const stable = event("1.12.0", "false");
  const checked = [];
  const git = (...args) => {
    if (args[0] === "rev-parse") return head;
    checked.push(args);
  };
  assert.equal(verifiedChannel(pkg("1.12.0"), stable, git), "stable");
  assert.deepEqual(checked, [["merge-base", "--is-ancestor", head, "refs/remotes/origin/main"]]);
  const offMain = (...args) => {
    if (args[0] === "merge-base") throw new Error("outside main");
    return head;
  };
  assert.throws(() => verifiedChannel(pkg("1.12.0"), { ...stable, POSTIE_ALPHA_1_SHA: head }, offMain), /outside main/);
});

test("a missing or conflicting GitHub prerelease flag stops staging", () => {
  for (const flag of ["true", "", undefined]) assert.throws(() => releaseChannel(pkg("0.3.0"), "v0.3.0", flag));
  for (const flag of ["false", "", undefined]) {
    assert.throws(() => releaseChannel(pkg("0.3.0-alpha.1"), "v0.3.0-alpha.1", flag));
  }
});

test("a mismatched tag or package never stages", () => {
  for (const env of [{ ...alpha, GITHUB_SHA: other }, { ...alpha, GITHUB_REF: "refs/heads/main" }]) {
    assert.throws(() => verifiedChannel(alphaPkg, env, () => head), /must agree/);
  }
  const retagged = (...args) => args.at(-1).startsWith("refs/tags/") ? other : head;
  assert.throws(() => verifiedChannel(alphaPkg, alpha, retagged), /must agree/);
  assert.throws(() => releaseChannel(pkg("0.3.0-alpha.1"), "v0.3.0-alpha.2", "true"));
  assert.throws(() => releaseChannel(pkg("0.3.0"), "0.3.0", "false"));
  assert.throws(() => releaseChannel({ name: "other", version: "0.3.0" }, "v0.3.0", "false"));
});

test("unapproved channels and invalid versions fail closed", () => {
  for (const version of ["0.3.0-beta.1", "0.3.0-alpha", "0.3.0-alpha.01", "00.3.0", "0.3.0+build", "0.3.0-rc.1"]) {
    for (const flag of ["true", "false"]) assert.throws(() => releaseChannel(pkg(version), "v" + version, flag));
  }
});
