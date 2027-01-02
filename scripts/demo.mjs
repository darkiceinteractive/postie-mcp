import { spawn } from "node:child_process";
import { readFile, mkdir, mkdtemp, writeFile, rm } from "node:fs/promises";
import { createServer } from "node:net";
import { join, resolve } from "node:path";
import { build } from "esbuild";

const check = process.argv.slice(2).includes("--check");
const research = process.argv.slice(2).includes("--research");
const isolated = check || (research && process.env.POSTIE_TEST_PORTS === "1");
const port = isolated ? 18791 : 8791;
const fakePort = port + 1;
const origin = "http://127.0.0.1:" + port;
const fake = "http://127.0.0.1:" + fakePort;
if (process.argv.slice(2).some(arg => arg !== "--check" && arg !== "--research") || process.argv.slice(2).length > 1) throw new Error("Usage: node scripts/demo.mjs [--check|--research]");
const ids = { ZOHO_CLIENT_ID: "", GOOGLE_CLIENT_ID: "test-client.apps.googleusercontent.com", MICROSOFT_CLIENT_ID: "11111111-2222-3333-4444-555555555555" };
for (const [name, expected] of Object.entries(ids)) {
  if (process.env[name] && process.env[name] !== expected) throw new Error(`${name} is configured with a non-demo value`);
}
for (const file of [".dev.vars", ".dev.vars.local", ".env", ".env.local"]) {
  const contents = await readFile(file, "utf8").catch(error => error.code === "ENOENT" ? "" : Promise.reject(error));
  for (const [name, expected] of Object.entries(ids)) {
    const match = contents.match(new RegExp(`^\\s*(?:export\\s+)?${name}\\s*=\\s*["']?([^"'\\s#]+)`, "m"));
    if (match && match[1] !== expected) throw new Error(`${name} in ${file} is configured with a non-demo value`);
  }
}
const vars = {
  DEMO_MODE: "1", OWNER_EMAILS: "owner@example.test", TOKEN_KEY: "AAECAwQFBgcICQoLDA0ODxAREhMUFRYXGBkaGxwdHh8=",
  ...ids, GOOGLE_CLIENT_SECRET: "fake-google-secret", MICROSOFT_CLIENT_SECRET: "fake-entra-secret-value",
  PUBLIC_URL: origin, CHAT_API_BASE: fake + "/chat",
  GMAIL_API_BASE: fake + "/gmail", GOOGLE_API_BASE: fake + "/gapi",
  GOOGLE_OAUTH_BASE: fake + "/oauth", GOOGLE_AUTH_URL: fake + "/auth",
  MICROSOFT_LOGIN_BASE: fake + "/mslogin", GRAPH_API_BASE: fake + "/graph",
};
const baseEnv = check || research ? Object.fromEntries(["PATH", "HOME", "TMPDIR", "SYSTEMROOT"].filter(key => process.env[key]).map(key => [key, process.env[key]])) : { ...process.env };
const childEnv = { ...baseEnv, CI: "1", WRANGLER_HIDE_BANNER: "true", WRANGLER_SEND_METRICS: "false", DO_NOT_TRACK: "1" };
const children = new Set();
const terminated = new WeakSet();
let interrupted = false, stopping = false, unexpected, scratch;
function start(command, args, env, persistent = false) {
  const child = spawn(command, args, { stdio: "inherit", env, detached: process.platform !== "win32" });
  children.add(child);
  child.on("error", () => { children.delete(child); if (!stopping) unexpected = "A demo process failed to start"; });
  child.on("exit", (code, signal) => {
    children.delete(child);
    if (persistent && !stopping) unexpected = `A demo process exited (${signal || code})`;
  });
  return child;
}
function signalChild(child, signal) {
  if (!child.pid) return;
  if (signal === "SIGTERM" && terminated.has(child)) return;
  try { if (process.platform === "win32") child.kill(signal); else process.kill(-child.pid, signal); }
  catch (error) {
    if (error.code === "EPERM") { try { child.kill(signal); } catch (fallback) { if (fallback.code !== "ESRCH") throw fallback; } }
    else if (error.code !== "ESRCH") throw error;
  }
  if (signal === "SIGTERM") terminated.add(child);
}
async function shutdown() {
  stopping = true;
  const alive = [...children];
  const exited = Promise.all(alive.map(child => new Promise(resolve => {
    if (child.exitCode !== null || child.signalCode !== null) resolve(); else child.once("exit", resolve);
  })));
  for (const child of alive) signalChild(child, "SIGTERM");
  let timer;
  await Promise.race([exited, new Promise(resolve => { timer = setTimeout(resolve, 3000); })]);
  clearTimeout(timer);
  for (const child of children) signalChild(child, "SIGKILL");
  await exited;
  if ((check || research) && scratch) await rm(scratch, { recursive: true, force: true });
}
for (const signal of ["SIGINT", "SIGTERM"]) process.on(signal, () => {
  interrupted = true; unexpected = `Interrupted by ${signal}`;
  for (const child of children) signalChild(child, "SIGTERM");
});
function ensureRunning() { if (unexpected) throw new Error(unexpected); }
async function freePort(port) {
  const server = createServer();
  await new Promise((resolve, reject) => { server.once("error", reject); server.listen(port, "127.0.0.1", resolve); });
  await new Promise((resolve, reject) => server.close(error => error ? reject(error) : resolve()));
}
async function waitReady(url, init = {}) {
  const deadline = Date.now() + 60_000;
  while (Date.now() < deadline) {
    ensureRunning();
    try {
      const response = await fetch(url, { ...init, redirect: "error", signal: AbortSignal.timeout(1000) });
      if (response.ok && url.endsWith("/__ready")) {
        const reader = response.body?.getReader(); let text = "", size = 0; const decoder = new TextDecoder();
        while (reader) {
          const { value, done } = await reader.read(); if (done) break;
          size += value.length;
          if (size > 1024) { void reader.cancel(); throw new Error("Invalid fake readiness response"); }
          text += decoder.decode(value, { stream: true });
        }
        if (JSON.parse(text + decoder.decode()).ready === true) return;
      } else {
        await response.body?.cancel();
        if (response.ok) return;
      }
      if (response.status >= 400 && response.status < 500) throw new Error(`Demo setup failed: ${response.status}`);
    } catch (error) {
      if (error instanceof Error && error.message.startsWith("Demo setup failed")) throw error;
    }
    await new Promise(resolve => setTimeout(resolve, 250));
  }
  throw new Error(`Demo did not become ready: ${new URL(url).port}`);
}
async function runCheck(file) {
  ensureRunning();
  const child = start(process.execPath, [file], childEnv);
  const code = await new Promise((resolve, reject) => { child.once("error", reject); child.once("exit", (status, signal) => resolve(signal ? 1 : status)); });
  ensureRunning();
  if (code !== 0) throw new Error(`${file} failed (${code})`);
}
try {
  for (const candidate of [port, fakePort]) {
    try { await freePort(candidate); } catch (error) { if (error.code === "EADDRINUSE") throw new Error(`Demo port ${candidate} is already in use`); throw error; }
  }
  await mkdir(".wrangler", { recursive: true });
  scratch = check || research ? await mkdtemp(`.wrangler/${research ? "research-preview" : "demo-check"}-`) : ".wrangler/demo";
  await mkdir(scratch, { recursive: true });
  if (check || research) { childEnv.HOME = resolve(scratch); childEnv.XDG_CONFIG_HOME = resolve(scratch, "config"); }
  const fakePath = join(scratch, "fake-server.mjs"), envPath = join(scratch, "demo.env");
  await build({ entryPoints: ["scripts/fake-server.ts"], bundle: true, platform: "node", format: "esm", packages: "external", outfile: fakePath });
  await writeFile(envPath, Object.entries(vars).map(([key, value]) => `${key}=${value}`).join("\n") + "\n", { mode: 0o600 });
  start(process.execPath, [fakePath], { ...childEnv, POSTIE_FAKE_PORT: String(fakePort) }, true);
  await waitReady(fake + "/__ready");
  const config = check && process.env.POSTIE_TEST_PACKAGE
    ? ["--config", join(process.env.POSTIE_TEST_PACKAGE, "wrangler.jsonc")] : [];
  if (config.length) console.log("Checking the Worker from the installed npm tarball");
  if (isolated) {
    config.push("--define", "POSTIE_TEST_PORTS:true");
    childEnv.POSTIE_TEST_PORTS = "1";
  }
  start(process.execPath, ["node_modules/wrangler/bin/wrangler.js", "dev", ...config, "--local", "--ip", "127.0.0.1", "--port", String(port), "--persist-to", resolve(scratch), "--env-file", resolve(envPath)], childEnv, true);
  await waitReady(origin + "/__demo/setup", { method: "POST" });
  console.log(`${research ? "Research preview" : "Demo"} ready at ${origin}/`);
  if (research) {
    console.log("Synthetic Google and Microsoft accounts only. MCP: " + origin + "/mcp");
    await runCheck("scripts/health.mjs");
    console.log("Nine-area synthetic read checks passed. Press Ctrl+C to stop.");
  }
  if (check) {
    await runCheck("scripts/health.mjs");
    await runCheck("scripts/transport-check.mjs");
    console.log("Demo checks passed");
  } else {
    while (!unexpected) await new Promise(resolve => setTimeout(resolve, 250));
    ensureRunning();
  }
} catch (error) {
  console.error(error instanceof Error ? error.message : "Demo failed");
  process.exitCode = interrupted ? 130 : 1;
} finally { await shutdown(); }
