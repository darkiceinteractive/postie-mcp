import assert from "node:assert/strict";
import test from "node:test";
import { releaseChannel } from "../../scripts/release-channel.mjs";

const pkg = version => ({ name: "postie-mcp", version });

test("a numbered GitHub alpha is staged on the alpha channel", () => {
  assert.equal(releaseChannel(pkg("0.3.0-alpha.1"), "v0.3.0-alpha.1", "true"), "alpha");
});

test("a matching stable release retains the stable channel", () => {
  assert.equal(releaseChannel(pkg("1.12.0"), "v1.12.0", "false"), "stable");
});

test("a missing or conflicting GitHub prerelease flag stops staging", () => {
  for (const flag of ["true", "", undefined]) assert.throws(() => releaseChannel(pkg("0.3.0"), "v0.3.0", flag));
  for (const flag of ["false", "", undefined]) {
    assert.throws(() => releaseChannel(pkg("0.3.0-alpha.1"), "v0.3.0-alpha.1", flag));
  }
});

test("a mismatched tag or package never stages", () => {
  assert.throws(() => releaseChannel(pkg("0.3.0-alpha.1"), "v0.3.0-alpha.2", "true"));
  assert.throws(() => releaseChannel(pkg("0.3.0"), "0.3.0", "false"));
  assert.throws(() => releaseChannel({ name: "other", version: "0.3.0" }, "v0.3.0", "false"));
});

test("unapproved channels and invalid versions fail closed", () => {
  for (const version of ["0.3.0-beta.1", "0.3.0-alpha", "0.3.0-alpha.01", "00.3.0", "0.3.0+build", "0.3.0-rc.1"]) {
    for (const flag of ["true", "false"]) assert.throws(() => releaseChannel(pkg(version), "v" + version, flag));
  }
});
