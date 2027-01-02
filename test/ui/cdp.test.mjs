// When Chrome does not start, the error says how it ended and what it printed.
import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { launchChrome } from "./cdp.mjs";

const skip = process.platform === "win32" && "uses a shell script in place of Chrome";

async function fakeChrome(t, body) {
  const dir = await mkdtemp(join(tmpdir(), "fake-chrome-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, "chrome");
  await writeFile(path, `#!/bin/sh\n${body}\n`, { mode: 0o755 });
  return path;
}

test("a Chrome that exits reports its exit code and its last output", { skip }, async (t) => {
  const path = await fakeChrome(t, 'i=0; while [ $i -lt 500 ]; do echo "line $i of the start" >&2; i=$((i+1)); done\necho "no usable sandbox" >&2\nexit 21');
  await assert.rejects(launchChrome(path), (e) => {
    assert.match(e.message, /^Chrome did not start: it exited with 21\n/);
    assert.match(e.message, /no usable sandbox$/);
    assert.ok(e.message.length < 4200, `the message has ${e.message.length} characters`);
    return true;
  });
});

test("a Chrome that hangs reports the wait and its last output", { skip }, async (t) => {
  const path = await fakeChrome(t, 'echo "waiting for the bus" >&2\nexec sleep 60');
  await assert.rejects(launchChrome(path, 2000), { message: "Chrome did not start: no debugging port after 2 s\nwaiting for the bus" });
});

test("a Chrome that prints nothing says so", { skip }, async (t) => {
  const path = await fakeChrome(t, "kill -9 $$");
  await assert.rejects(launchChrome(path), { message: "Chrome did not start: it exited with SIGKILL\nIt printed nothing." });
});
