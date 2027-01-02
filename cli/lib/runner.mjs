// Starts child processes. realRunner is the only place the installer spawns anything; tests pass a fake with the same shape.
// Output that is echoed to the terminal is redacted first, so a secret in a child's output is never shown.
import { spawn } from "node:child_process";
import { redact } from "./validate.mjs";

// Characters allowed in an argument when a shell is involved (npx on Windows).
const SAFE_SHELL_ARG = /^[A-Za-z0-9_.:=/@,-]+$/;

/**
 * The file, arguments and spawn options for a command. Pure, so the Windows rule can be tested anywhere.
 * On Windows npx is a .cmd file that only runs through a shell, so every argument must be shell-inert.
 */
export function spawnOptions(cmd, { cwd, env, mode = "capture", platform = process.platform } = {}) {
  let [file, ...args] = cmd;
  const stdio = mode === "inherit" ? "inherit" : mode === "tee" ? ["inherit", "pipe", "pipe"] : ["pipe", "pipe", "pipe"];
  const opts = { cwd, env, stdio };
  if (platform === "win32" && file === "npx") {
    for (const a of args) {
      if (!SAFE_SHELL_ARG.test(a)) throw new Error(`refusing to run npx through a shell with an unsafe argument: ${JSON.stringify(a)}`);
    }
    // cmd.exe reads a bare comma as a separator.
    args = args.map((a) => (a.includes(",") ? `"${a}"` : a));
    file = "npx.cmd";
    opts.shell = true;
  }
  return { file, args, opts };
}

/**
 * The only place a subprocess is started. Tests replace it.
 * mode: "capture" (default), "tee" (the child keeps the terminal's stdin; stdout and stderr are captured and
 * echoed as they arrive), "inherit" (hand the whole terminal over).
 * redactValues are removed from echoed text. sinks are where tee writes (tests replace them).
 * Resolves to { code, stdout, stderr }; never rejects.
 */
export function realRunner(cmd, { input, cwd, env, mode = "capture", timeoutMs = 600000, redactValues = [], sinks = { out: process.stdout, err: process.stderr } } = {}) {
  return new Promise((resolve) => {
    let spec;
    let child;
    try {
      spec = spawnOptions(cmd, { cwd, env, mode });
      child = spawn(spec.file, spec.args, spec.opts);
    } catch (e) {
      resolve({ code: e.code === "ENOENT" ? 127 : 1, stdout: "", stderr: `${cmd[0]}: ${e.message}` });
      return;
    }
    let stdout = "";
    let stderr = "";
    let settled = false;
    const done = (r) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve(r);
    };
    const timer = setTimeout(() => {
      child.kill("SIGKILL");
      done({ code: 124, stdout, stderr: stderr + `${cmd[0]}: timed out after ${timeoutMs / 1000}s` });
    }, timeoutMs);
    if (mode !== "inherit") {
      child.stdout.on("data", (d) => {
        stdout += d;
        if (mode === "tee") sinks.out.write(redact(String(d), redactValues));
      });
      child.stderr.on("data", (d) => {
        stderr += d;
        if (mode === "tee") sinks.err.write(redact(String(d), redactValues));
      });
      if (mode !== "tee") {
        child.stdin.on("error", () => {});
        if (input !== undefined) child.stdin.write(input);
        child.stdin.end();
      }
    }
    child.on("error", (e) => done({ code: e.code === "ENOENT" ? 127 : 1, stdout, stderr: e.code === "ENOENT" ? `${cmd[0]}: command not found` : `${cmd[0]}: ${e.message}` }));
    child.on("close", (code) => done({ code: code ?? 1, stdout, stderr }));
  });
}
