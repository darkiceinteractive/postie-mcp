// Minimal headless Chrome driver over the DevTools protocol. Node built-ins only (global WebSocket and fetch).
import { spawn } from "node:child_process";
import { existsSync } from "node:fs";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";

export const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const MAC_PATHS = [
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/Applications/Chromium.app/Contents/MacOS/Chromium",
  "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
];
const PATH_NAMES = ["google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "chrome", "microsoft-edge"];

// CHROME_PATH wins. Returns null when nothing is found.
export function findChrome() {
  if (process.env.CHROME_PATH) return existsSync(process.env.CHROME_PATH) ? process.env.CHROME_PATH : null;
  for (const p of MAC_PATHS) if (existsSync(p)) return p;
  for (const dir of (process.env.PATH || "").split(delimiter)) {
    for (const name of PATH_NAMES) {
      const p = join(dir, name);
      if (dir && existsSync(p)) return p;
    }
  }
  return null;
}

// Chrome picks its own debugging port (0) and reports it in DevToolsActivePort, so parallel runs cannot collide.
export async function launchChrome(chromePath, waitMs = 30_000) {
  const profile = await mkdtemp(join(tmpdir(), "ui-chrome-"));
  const proc = spawn(
    chromePath,
    ["--headless=new", "--disable-gpu", "--hide-scrollbars", "--no-first-run", "--no-default-browser-check", "--no-sandbox", "--remote-debugging-port=0", `--user-data-dir=${profile}`, "about:blank"],
    { stdio: ["ignore", "ignore", "pipe"] },
  );
  let exited = false;
  let ending = `no debugging port after ${waitMs / 1000} s`;
  proc.once("exit", (code, signal) => {
    exited = true;
    ending = `it exited with ${signal ?? code}`;
  });
  let output = "";
  proc.stderr.setEncoding("utf8").on("data", (text) => (output = (output + text).slice(-4000)));
  const outputEnd = new Promise((r) => proc.stderr.once("close", r));
  let port;
  for (let i = 0; i < waitMs / 250 && !port; i++) {
    if (exited) break;
    try {
      port = Number((await readFile(join(profile, "DevToolsActivePort"), "utf8")).split("\n")[0]);
    } catch {
      await sleep(250);
    }
  }
  const close = async () => {
    if (!exited) {
      const done = new Promise((r) => proc.once("exit", r));
      proc.kill();
      await Promise.race([done, sleep(3000)]);
    }
    proc.stderr.destroy();
    await rm(profile, { recursive: true, force: true }).catch(() => {});
  };
  if (!port) {
    const reason = ending;
    if (exited) await Promise.race([outputEnd, sleep(1000)]);
    await close();
    throw new Error(`Chrome did not start: ${reason}\n${output.trim() || "It printed nothing."}`);
  }
  return { port, close };
}

export async function pageEndpoint(port) {
  for (let i = 0; i < 60; i++) {
    try {
      const list = await (await fetch(`http://127.0.0.1:${port}/json/list`)).json();
      const page = list.find((t) => t.type === "page");
      if (page) return page.webSocketDebuggerUrl;
    } catch {}
    await sleep(250);
  }
  throw new Error("Chrome has no page target");
}

export async function connect(wsUrl) {
  const ws = new WebSocket(wsUrl);
  await new Promise((res, rej) => {
    ws.onopen = res;
    ws.onerror = () => rej(new Error("DevTools socket failed"));
  });
  let id = 0;
  const waiting = new Map();
  const handlers = new Set();
  ws.onmessage = (ev) => {
    const m = JSON.parse(ev.data);
    if (m.id && waiting.has(m.id)) {
      const { res, rej } = waiting.get(m.id);
      waiting.delete(m.id);
      if (m.error) rej(new Error(m.error.message));
      else res(m.result);
    } else for (const h of handlers) h(m);
  };
  return {
    send: (method, params = {}) =>
      new Promise((res, rej) => {
        const n = ++id;
        waiting.set(n, { res, rej });
        ws.send(JSON.stringify({ id: n, method, params }));
      }),
    on(handler) {
      handlers.add(handler);
      return () => handlers.delete(handler);
    },
    close: () => ws.close(),
  };
}

// Lines describing console output, uncaught errors and browser log entries (CSP violations arrive as Log entries).
export function describeEvent(m) {
  if (m.method === "Log.entryAdded") {
    const e = m.params.entry;
    return `log ${e.level} ${e.source}: ${e.text} ${e.url || ""}`.trim();
  }
  if (m.method === "Runtime.consoleAPICalled") return `console.${m.params.type}: ${m.params.args.map((a) => a.value ?? a.description).join(" ")}`;
  if (m.method === "Runtime.exceptionThrown") return `exception: ${m.params.exceptionDetails.text} ${m.params.exceptionDetails.exception?.description || ""}`.trim();
  return null;
}
