import { test } from "node:test";
import assert from "node:assert/strict";
import { PassThrough } from "node:stream";
import { createIo } from "../lib/io.mjs";

function fakeTerminal({ tty = true } = {}) {
  const stdin = new PassThrough();
  stdin.isTTY = tty;
  stdin.isRaw = false;
  stdin.rawCalls = [];
  stdin.setRawMode = (v) => {
    stdin.isRaw = v;
    stdin.rawCalls.push(v);
    return stdin;
  };
  const stdout = new PassThrough();
  stdout.text = "";
  stdout.on("data", (d) => (stdout.text += d));
  return { stdin, stdout };
}

const tick = () => new Promise((r) => setTimeout(r, 20));

test("suspend leaves raw mode and pauses input; resume restores both", async () => {
  const { stdin, stdout } = fakeTerminal();
  const io = createIo({ stdin, stdout, exit: () => {} });
  assert.equal(stdin.isRaw, true, "readline puts a terminal into raw mode");
  io.suspend();
  assert.equal(stdin.isRaw, false);
  assert.equal(stdin.isPaused(), true);
  io.resume();
  assert.equal(stdin.isRaw, true);
  assert.equal(stdin.isPaused(), false);
  io.close();
});

test("suspend on a non-terminal does not touch raw mode", async () => {
  const { stdin, stdout } = fakeTerminal({ tty: false });
  const io = createIo({ stdin, stdout, exit: () => {} });
  io.suspend();
  io.resume();
  assert.deepEqual(stdin.rawCalls, []);
  io.close();
});

test("Ctrl-C during hidden input restores echo and exits with 130", async () => {
  const { stdin, stdout } = fakeTerminal();
  const exits = [];
  const io = createIo({ stdin, stdout, exit: (c) => exits.push(c) });
  const pending = io.askSecret("Secret: ").catch(() => "closed");
  await tick();
  stdin.write("hunter2");
  await tick();
  assert.ok(!stdout.text.includes("hunter2"), "typed characters are not echoed");
  stdin.write("\x03");
  await tick();
  assert.deepEqual(exits, [130]);
  assert.ok(stdout.text.endsWith("\n"), "the cursor is moved off the prompt line");
  stdout.text = "";
  stdin.write("visible\r");
  await tick();
  assert.ok(stdout.text.includes("visible"), "echo is back on after the interrupt");
  io.close();
  await pending;
});
