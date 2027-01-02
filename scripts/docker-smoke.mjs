// Run from the checkout with Node 22 and Docker on Linux x64. No host ports or provider credentials.
import { spawnSync } from "node:child_process";
import { randomUUID } from "node:crypto";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { verifyServer } from "../cli/lib/verify.mjs";

const origin = "http://127.0.0.1:8787";
const root = join(import.meta.dirname, "..");
const settings = {
  OWNER_EMAILS: "owner@example.test",
  TOKEN_KEY: Buffer.alloc(32, 7).toString("base64"),
  GOOGLE_CLIENT_ID: "test-client.apps.googleusercontent.com",
  GOOGLE_CLIENT_SECRET: "test-client-secret",
  PUBLIC_URL: origin,
};

async function probe() {
  let checks;
  for (let attempt = 0; attempt < 30; attempt++) {
    checks = await verifyServer(origin, { fetch, userAgent: "postie-docker-check", timeoutMs: 2000 });
    if (!checks.some(check => check.name === "reachable")) break;
    await delay(500);
  }
  for (const check of checks) console.log(`${check.ok ? "ok" : "FAIL"} ${check.name}`);
  if (checks.length !== 5 || checks.some(check => !check.ok)) process.exitCode = 1;
}

function redact(text) {
  return text.replaceAll(settings.TOKEN_KEY, "[redacted]").replaceAll(settings.GOOGLE_CLIENT_SECRET, "[redacted]");
}

function docker(...args) {
  const result = spawnSync("docker", args, { cwd: root, encoding: "utf8", timeout: args[0] === "build" ? 480000 : 90000 });
  if (result.error || result.status !== 0) {
    throw new Error(redact(`docker ${args[0]} failed: ${result.error?.message ?? ""}\n${result.stdout ?? ""}${result.stderr ?? ""}`));
  }
  // Docker returns container stderr on the client's stderr, even for a successful logs command.
  return (result.stdout + (args[0] === "logs" ? result.stderr : "")).trim();
}

const bind = (source, target) => `type=bind,source=${source},target=${target},readonly`;

async function checkImage(image, brokenConfig) {
  const id = docker("create", "--network", "none",
    ...Object.entries(settings).flatMap(([key, value]) => ["--env", `${key}=${value}`]),
    ...(brokenConfig ? ["--mount", bind(brokenConfig, "/app/workerd.capnp")] : []), image);
  try {
    docker("start", id);
    if (brokenConfig) {
      for (let i = 0; i < 40 && docker("inspect", "-f", "{{.State.Running}}", id) === "true"; i++) await delay(250);
      const exit = docker("inspect", "-f", "{{.State.Status}} {{.State.ExitCode}}", id);
      if (!/^exited [1-9]\d*$/.test(exit) || !/No such module ["']path-guard\.js["']/.test(docker("logs", id))) {
        throw new Error("Expected workerd to reject the missing path-guard.js module");
      }
      console.log("ok missing path-guard.js prevents startup");
      return;
    }
    // The shipped image has no Node binary. Share its loopback with a short-lived verifier.
    console.log(docker("run", "--rm", "--network", `container:${id}`,
      "--mount", bind(import.meta.filename, "/scripts/docker-smoke.mjs"),
      "--mount", bind(join(root, "cli/lib/verify.mjs"), "/cli/lib/verify.mjs"),
      "node:22-bookworm-slim", "node", "/scripts/docker-smoke.mjs", "--probe"));
  } catch (error) {
    console.error(redact(docker("logs", "--tail", "100", id)));
    throw error;
  } finally {
    docker("rm", "--force", "--volumes", id);
  }
}

async function smoke() {
  const image = `postie-check:${randomUUID()}`;
  const scratch = mkdtempSync(join(tmpdir(), "postie-docker-"));
  try {
    docker("build", "--platform", "linux/amd64", "--tag", image, ".");
    try {
      await checkImage(image);
      const config = readFileSync(join(root, "workerd.capnp"), "utf8");
      const broken = config.replace(/^.*name = "path-guard\.js".*$/m, "");
      if (broken === config) throw new Error("Could not remove the path-guard.js module from the test copy");
      const path = join(scratch, "workerd.capnp");
      writeFileSync(path, broken, { mode: 0o644 });
      await checkImage(image, path);
    } finally {
      docker("image", "rm", image);
    }
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
}

if (process.argv[2] === "--probe") await probe();
else await smoke();
