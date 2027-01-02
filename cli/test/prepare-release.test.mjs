import assert from "node:assert/strict";
import { test } from "node:test";
import { readFileSync } from "node:fs";
import { candidate, plan } from "../../scripts/prepare-release.mjs";

test("rehearse the next patch or a prepared stable version", () => {
  assert.equal(candidate("0.3.9", "", "0.3.9"), "0.3.10");
  assert.equal(candidate("0.4.0", "", "0.3.9"), "0.4.0");
  assert.equal(candidate("0.4.0", "0.4.0", "0.3.9"), "0.4.0");
  assert.equal(candidate("0.3.9", "minor"), "0.4.0");
  assert.equal(candidate("0.3.9", "major"), "1.0.0");
  assert.equal(candidate("0.3.9", "1.2.3"), "1.2.3");
});

test("refuse malformed, stale or already released versions", () => {
  for (const bad of ["0.3.9", "0.3.2", "0.03.10", "v1.0.0", "1.1.0-alpha.1", "1.0", "next", "1.0.0\n", "1.0.0; echo"]) {
    assert.throws(() => candidate("0.3.9", bad, "0.3.9"));
  }
  assert.throws(() => candidate("0.3.9", "0.3.9"));
  assert.throws(() => candidate("0.3.9", "1.0.0", "0.3.10"));
  assert.throws(() => candidate("0.3.9", "minor", ""));
});

test("all manifests move together, including the lock root but no dependencies", () => {
  const read = path => readFileSync(new URL("../../" + path, import.meta.url), "utf8");
  const current = plan(read).version;
  const { changes, version } = plan(read, { requested: "minor" });
  assert.equal(changes.size, 4);
  assert.notEqual(version, current);
  assert.equal(plan(path => changes.get(path)).version, version);
  const lock = JSON.parse(read("package-lock.json"));
  lock.version = lock.packages[""].version = version;
  assert.deepEqual(JSON.parse(changes.get("package-lock.json")), lock);
  assert.throws(() => plan(path => path === "server.json" ? read(path) : changes.get(path)), /mismatch/);
  lock.packages[""].version = current;
  assert.throws(() => plan(path => path === "package-lock.json" ? JSON.stringify(lock) : changes.get(path)), /root mismatch/);
  assert.throws(() => plan(path => path === "package.json" ? "{}" : read(path)), /identity/);
});
