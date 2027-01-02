import { main } from "../lib/main.mjs";

export const SECRET_ENV = {
  GOOGLE_CLIENT_ID: "cid-test-1234.apps.example.test",
  GOOGLE_CLIENT_SECRET: "csecret-test-5678",
  OWNER_EMAILS: "owner@example.test",
};
export const WORKER_URL = "https://gmail-accounts.me.workers.dev";
export const PROJECT = { dir: "/proj", pkg: { name: "mail-hub", version: "1.2.3" }, workerName: "gmail-accounts" };

/** Every secret the installer sets, as on a Worker it has finished setting up. */
export const INSTALLED = ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"];

/** What `wrangler secret list` answers for a Worker that does not exist. */
export const missingWorker = (name = PROJECT.workerName) => ({ code: 1, stdout: "", stderr: `\u2718 [ERROR] Worker "${name}" not found.\n\n  If this is a new Worker, run \`wrangler deploy\` first to create it.` });

export class FakeRunner {
  // `deployed` is whether the Worker exists and `existing` is the names of its secrets. They are separate, because a Worker set up in the
  // browser with SETUP_CODE stored as a plain variable exists and lists no secret: { deployed: true, existing: [] }.
  constructor({ existing = [], deployed = existing.length > 0, loggedIn = true, fail = [], listOutput, deployOutput, hasClaude = false, oldWrangler = false } = {}) {
    this.calls = [];
    Object.assign(this, { existing: [...existing], deployed, loggedIn, fail, listOutput, hasClaude, oldWrangler });
    this.deployOutput = deployOutput ?? `Deployed gmail-accounts triggers\n  ${WORKER_URL}\n`;
  }

  get puts() {
    return this.calls.filter((c) => c.cmd[0] === "wrangler" && c.cmd[1] === "secret" && c.cmd[2] === "put");
  }

  wrangler(sub) {
    return this.calls.filter((c) => c.cmd[0] === "wrangler" && c.cmd[1] === sub);
  }

  async __call(cmd, opts = {}) {
    this.calls.push({ cmd: [...cmd], input: opts.input, mode: opts.mode, cwd: opts.cwd, env: opts.env });
    const key = cmd.join(" ");
    if (this.fail.some((f) => key.includes(f))) return { code: 1, stdout: "", stderr: "boom" };
    if (cmd[0] === "claude") return this.hasClaude ? { code: 0, stdout: "ok", stderr: "" } : { code: 127, stdout: "", stderr: "not found" };
    if (cmd[0] !== "wrangler") return { code: 0, stdout: "", stderr: "" };
    const [, a, b] = cmd;
    if (a === "--version") return { code: 0, stdout: "4.0.0\n", stderr: "" };
    if (a === "whoami" && cmd.includes("--json")) {
      if (this.oldWrangler) return { code: 1, stdout: "", stderr: "Unknown argument: json" };
      return this.loggedIn ? { code: 0, stdout: JSON.stringify({ loggedIn: true }), stderr: "" } : { code: 1, stdout: "", stderr: "Not logged in" };
    }
    // Plain whoami exits 0 even when logged out, as the real one does.
    if (a === "whoami") return { code: 0, stdout: this.loggedIn ? "logged in" : "You are not authenticated", stderr: "" };
    if (a === "login") {
      this.loggedIn = true;
      return { code: 0, stdout: "", stderr: "" };
    }
    if (a === "secret" && b === "list") {
      if (this.listOutput !== undefined) return { code: 0, stdout: this.listOutput, stderr: "" };
      if (!this.deployed) return missingWorker(cmd.includes("--name") ? cmd[cmd.indexOf("--name") + 1] : undefined);
      return { code: 0, stdout: JSON.stringify(this.existing.map((name) => ({ name, type: "secret_text" }))), stderr: "" };
    }
    if (a === "secret" && b === "put" && !this.existing.includes(cmd[3])) this.existing.push(cmd[3]);
    if (a === "deploy") {
      this.deployed = true;
      return { code: 0, stdout: this.deployOutput, stderr: "" };
    }
    return { code: 0, stdout: "", stderr: "" };
  }
}

// Class fields cannot be callable, so expose a plain function bound to the instance.
export function makeRunner(opts) {
  const r = new FakeRunner(opts);
  const fn = (cmd, o) => r.__call(cmd, o);
  return Object.defineProperties(fn, {
    calls: { get: () => r.calls },
    puts: { get: () => r.puts },
    wrangler: { value: (s) => r.wrangler(s) },
  });
}

function textStream() {
  const s = { text: "", write(t) { s.text += t; return true; } };
  return s;
}

/** Scripted terminal. answers: array consumed by ask/askSecret in order; `{secret: true}` is not needed, order is enough. */
export function fakeIo(answers) {
  const queue = [...answers];
  const io = {
    transcript: "",
    prompts: [],
    secretPrompts: [],
    events: [],
    suspend() { io.events.push("suspend"); },
    resume() { io.events.push("resume"); },
    say(t = "") { io.transcript += t + "\n"; },
    async ask(p) { io.prompts.push(p); io.transcript += p; if (!queue.length) throw new Error("no scripted answer for: " + p); return queue.shift(); },
    async askSecret(p) { io.secretPrompts.push(p); io.transcript += p; if (!queue.length) throw new Error("no scripted answer for: " + p); return queue.shift(); },
    close() {},
  };
  return io;
}

export function jsonResponse(status, body, headers = {}) {
  return new Response(typeof body === "string" ? body : JSON.stringify(body), { status, headers });
}

/** A fetch that behaves like a healthy deployed server unless `mode` says otherwise. */
export function fakeFetch(url, mode = "good", seen = []) {
  return async (target, init = {}) => {
    seen.push({ target, init });
    const path = target.slice(url.length);
    if (mode === "unreachable") throw Object.assign(new TypeError("fetch failed"), { cause: { code: "ECONNREFUSED" } });
    if (mode === "timeout") throw new DOMException("The operation timed out", "TimeoutError");
    if (path === "/mcp") {
      if (mode === "bad_mcp") return jsonResponse(200, {});
      if (mode === "no_metadata") return jsonResponse(401, {}, { "WWW-Authenticate": "Bearer" });
      const meta = mode === "wrong_origin" ? "http://localhost:8787" : url;
      return jsonResponse(401, {}, { "WWW-Authenticate": `Bearer resource_metadata="${meta}/.well-known/oauth-protected-resource/mcp"` });
    }
    if (path.startsWith("/.well-known/oauth-")) return mode === "bad_meta" ? jsonResponse(200, "<html>") : jsonResponse(200, { issuer: "x" });
    if (path === "/") return jsonResponse(200, "<html>ui</html>");
    return jsonResponse(404, {});
  };
}

/** Answers for the client detection: found is a list of binary names and app bundle names. */
export function fakeDetect(found = []) {
  const asked = [];
  const has = (kind) => (file) => {
    asked.push(`${kind}:${file}`);
    return found.includes(file);
  };
  return { asked, hasBinary: has("bin"), hasApp: has("app") };
}

export async function call(argv, opts = {}) {
  const out = textStream();
  const err = textStream();
  const runner = opts.runner ?? makeRunner();
  const io = opts.io;
  const code = await main(argv, {
    runner,
    env: opts.env ?? {},
    readStdin: async () => opts.stdin ?? "",
    fetch: opts.fetch ?? fakeFetch(WORKER_URL),
    out,
    err,
    makeIo: () => io,
    project: opts.project ?? PROJECT,
    wranglerCmd: ["wrangler"],
    nodeVersion: opts.nodeVersion ?? "22.12.0",
    platform: opts.platform ?? "darwin",
    sleep: async () => {},
    detect: opts.detect ?? fakeDetect(),
  });
  let json = null;
  try {
    json = JSON.parse(out.text);
  } catch {
    json = null;
  }
  return { code, json, raw: out.text + err.text, out: out.text, err: err.text, runner };
}
