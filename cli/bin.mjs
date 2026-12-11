#!/usr/bin/env node
// Everything in lib/ is imported only after the Node version check, because it may use syntax an old Node cannot parse.
import { MIN_NODE, nodeVersionOk, nodeVersionMessage, jsonCommandOf } from "./node-check.mjs";

function refuse(argv, message, extra) {
  const command = jsonCommandOf(argv);
  if (command) {
    process.stdout.write(JSON.stringify(Object.assign({ command, ok: false, error: message }, extra), null, 2) + "\n");
  } else {
    process.stderr.write(message + "\n");
  }
  process.exitCode = 1;
}

function readStdin() {
  return new Promise((resolve, reject) => {
    let text = "";
    process.stdin.setEncoding("utf8");
    process.stdin.on("data", (chunk) => { text += chunk; });
    process.stdin.on("end", () => resolve(text));
    process.stdin.on("error", reject);
  });
}

async function start() {
  const argv = process.argv.slice(2);
  const nodeVersion = process.versions.node;
  if (!nodeVersionOk(nodeVersion)) {
    refuse(argv, nodeVersionMessage(nodeVersion), { required: MIN_NODE, found: nodeVersion, next_action: `Install Node.js ${MIN_NODE} or newer, then re-run` });
    return;
  }
  const { main } = await import("./lib/main.mjs");
  const { realRunner } = await import("./lib/runner.mjs");
  const { loadProject, resolveWranglerCmd } = await import("./lib/project.mjs");
  const { createIo } = await import("./lib/io.mjs");
  const { realDetect } = await import("./lib/clients.mjs");

  let project;
  try {
    project = loadProject();
  } catch (e) {
    refuse(argv, String(e && e.message ? e.message : e),{ next_action: "Fix the Worker name in wrangler.jsonc or package.json, then re-run" });
    return;
  }

  process.exitCode = await main(argv, {
    runner: realRunner,
    env: process.env,
    readStdin,
    fetch: globalThis.fetch,
    out: process.stdout,
    err: process.stderr,
    makeIo: createIo,
    project,
    wranglerCmd: resolveWranglerCmd(),
    nodeVersion,
    platform: process.platform,
    sleep: (ms) => new Promise((r) => setTimeout(r, ms)),
    detect: realDetect(),
  });
}

start().catch((e) => {
  process.stderr.write((e && e.message ? e.message : String(e)) + "\n");
  process.exitCode = 1;
});
