// Terminal prompts for the guided setup. Secret answers are read with the echo muted and are never written back out.
// The streams come in as arguments so tests can drive it with fakes.
import { createInterface } from "node:readline";
import { Writable } from "node:stream";

/**
 * Terminal prompts: say(text), ask(prompt), askSecret(prompt) and close().
 * Lines are queued as they arrive so piped input is not lost between questions.
 * Hidden input works by muting the echo stream while the secret is typed.
 */
export function createIo({ stdin = process.stdin, stdout = process.stdout, exit = (code) => process.exit(code) } = {}) {
  let muted = false;
  let wasRaw = false;
  const echo = new Writable({ write(chunk, enc, cb) { if (!muted) stdout.write(chunk, enc); cb(); } });
  const rl = createInterface({ input: stdin, output: echo, terminal: Boolean(stdin.isTTY) });
  const queue = [];
  const waiters = [];
  let closed = false;
  rl.on("line", (line) => {
    const w = waiters.shift();
    if (w) w.resolve(line);
    else queue.push(line);
  });
  rl.on("close", () => {
    closed = true;
    for (const w of waiters.splice(0)) w.reject(new Error("input ended before the setup finished"));
  });
  const next = () => {
    if (queue.length) return Promise.resolve(queue.shift());
    if (closed) return Promise.reject(new Error("input ended before the setup finished"));
    return new Promise((resolve, reject) => waiters.push({ resolve, reject }));
  };
  return {
    say: (text = "") => stdout.write(text + "\n"),
    async ask(prompt) {
      stdout.write(prompt);
      return next();
    },
    async askSecret(prompt) {
      stdout.write(prompt);
      muted = true;
      // Ctrl-C in raw mode never reaches the process: restore echo here, or the shell is left silent.
      const onSigint = () => {
        muted = false;
        stdout.write("\n");
        exit(130);
      };
      rl.once("SIGINT", onSigint);
      try {
        return await next();
      } finally {
        rl.off("SIGINT", onSigint);
        muted = false;
        stdout.write("\n");
      }
    },
    /** Hand the terminal to a child with inherited stdio: stop reading and leave raw mode. */
    suspend() {
      rl.pause();
      wasRaw = Boolean(stdin.isRaw);
      if (wasRaw && typeof stdin.setRawMode === "function") stdin.setRawMode(false);
    },
    resume() {
      if (wasRaw && typeof stdin.setRawMode === "function") stdin.setRawMode(true);
      wasRaw = false;
      rl.resume();
    },
    close: () => rl.close(),
  };
}
