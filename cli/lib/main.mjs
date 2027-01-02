// Argument parsing and dispatch for every subcommand. All dependencies arrive in one object, so tests run it with fakes.
// Exit codes: 0 ok, 1 a check failed, 2 usage error. A JSON subcommand prints one JSON object on stdout, even for usage errors and --help.
// Secret values are never accepted as arguments, and every error text goes through redact() first.
import { parseArgs } from "node:util";
import { COMMANDS } from "./commands.mjs";
import { MIN_NODE, JSON_COMMANDS, nodeVersionOk, nodeVersionMessage, jsonCommandOf } from "../node-check.mjs";
import { runWizard } from "./wizard.mjs";
import { ValidationError, validWorkerName, scrubEnv, collectSecretValues, redact } from "./validate.mjs";
import { parseAreas } from "./areas.mjs";

// A bad command line. Its message never quotes the argument, which could be a secret typed by mistake.
class UsageError extends Error {}

const NO_SECRET_ARGS = "Secret values are never accepted as arguments";

const GLOBAL = ["name", "help", "version"];
// The extra options each command accepts. A command missing from here is unknown.
const COMMAND_FLAGS = {
  setup: ["areas"],
  check: [],
  deploy: ["yes", "areas", "allow-replace"],
  "google-steps": ["url", "areas"],
  "microsoft-steps": ["url"],
  "zoho-steps": ["url"],
  secrets: ["stdin", "rotate-token-key"],
  verify: ["url"],
  doctor: ["url"],
  connect: ["url"],
};
// Commands that take --url. Only verify and doctor contact the server; the others print text for that address.
const URL_REQUIRED = new Set(["google-steps", "microsoft-steps", "zoho-steps", "verify", "doctor", "connect"]);
const OPTIONS = {
  name: { type: "string" },
  help: { type: "boolean", short: "h" },
  version: { type: "boolean", short: "v" },
  url: { type: "string" },
  yes: { type: "boolean" },
  areas: { type: "string" },
  "allow-replace": { type: "boolean" },
  stdin: { type: "boolean" },
  "rotate-token-key": { type: "boolean" },
};

/** The --help text. `bin` is the package name. */
export function helpText(bin) {
  return `${bin}: set up your own MCP server for Google, Microsoft and Zoho accounts on Cloudflare Workers

Usage:
  ${bin} [setup]              guided setup (deploy, Google sign-in, secrets, verify, connect)
  ${bin} <command> [options]  one JSON object on stdout, always (usage errors and --help too);
                              exit 0 ok, 1 a check failed, 2 usage

Commands:
  check                       Node, wrangler and Cloudflare login state
  deploy [--areas LIST] [--yes] [--allow-replace]
                              show the plan; with approval run wrangler deploy. A new Worker
                              gets a TOKEN_KEY, yours from the environment or a generated one
  google-steps --url URL [--areas LIST]   Google Cloud console steps for the selected areas
  microsoft-steps --url URL   Microsoft Entra steps and exact values for URL (optional, for Microsoft accounts)
  zoho-steps --url URL        Zoho API console steps and exact values for URL (optional, for Zoho accounts)
  secrets [--stdin] [--rotate-token-key]
                              set secrets; values from GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET,
                              OWNER_EMAILS (and TOKEN_KEY, with --rotate-token-key) in the environment,
                              or a JSON object on stdin
  verify --url URL            check a running server
  doctor --url URL            check + verify, reports the first broken step
  connect --url URL           connection instructions for each detected MCP client

Global options:
  --name WORKER               prereleases default to postie-research, stable builds use wrangler.jsonc
  --areas LIST                comma-separated areas or all (wizard default: mail; required for deploy)
  -h, --help                  this text
  -v, --version               print the version

Secret values are never accepted as arguments and never printed.
`;
}

/**
 * Checks argv against COMMAND_FLAGS. Returns { command, values } (no command means setup) or throws UsageError.
 * --help and --version return before the other checks.
 */
export function parse(argv) {
  let parsed;
  try {
    parsed = parseArgs({ args: argv, options: OPTIONS, allowPositionals: true, strict: true });
  } catch (e) {
    // parseArgs messages quote the offending argument, which could be a secret typed by mistake.
    throw new UsageError(`unknown option or missing option value. ${NO_SECRET_ARGS}`);
  }
  const { values, positionals } = parsed;
  const command = positionals[0] ?? "setup";
  if (values.help || values.version) return { command, values };
  if (!Object.hasOwn(COMMAND_FLAGS, command)) throw new UsageError(`unknown command. ${NO_SECRET_ARGS}`);
  if (positionals.length > 1) throw new UsageError(`unexpected argument. ${NO_SECRET_ARGS}`);
  const allowed = new Set([...GLOBAL, ...COMMAND_FLAGS[command]]);
  for (const k of Object.keys(values)) if (!allowed.has(k)) throw new UsageError(`--${k} is not an option of ${command}`);
  if (URL_REQUIRED.has(command) && !values.url) throw new UsageError(`${command} requires --url`);
  if (values.name !== undefined && !validWorkerName(values.name)) throw new UsageError("--name must be a Worker name: letters, digits, hyphens and underscores, not starting with a hyphen");
  if (values.areas !== undefined) {
    try { values.areas = parseAreas(values.areas); } catch { throw new UsageError("--areas must contain valid, non-duplicate area names or all"); }
  }
  return { command, values };
}

/**
 * deps: { runner, env, readStdin, fetch, out, err, makeIo, project, wranglerCmd, nodeVersion, platform, sleep, detect }
 * Returns the exit code.
 */
export async function main(argv, deps) {
  const bin = deps.project.pkg.name;
  const writeJson = (command, obj) => deps.out.write(JSON.stringify({ command, ...obj }, null, 2) + "\n");
  if (!nodeVersionOk(deps.nodeVersion)) {
    const jsonCmd = jsonCommandOf(argv);
    if (jsonCmd) {
      writeJson(jsonCmd, { ok: false, error: nodeVersionMessage(deps.nodeVersion), required: MIN_NODE, found: deps.nodeVersion,
        next_action: `Install Node.js ${MIN_NODE} or newer, then re-run` });
    } else {
      deps.err.write(`${bin}: ${nodeVersionMessage(deps.nodeVersion)}\n`);
    }
    return 1;
  }
  let parsed;
  try {
    parsed = parse(argv);
  } catch (e) {
    if (!(e instanceof UsageError)) throw e;
    const jsonCmd = jsonCommandOf(argv);
    if (jsonCmd) {
      writeJson(jsonCmd, { ok: false, error: e.message, next_action: `Run \`${bin} ${jsonCmd} --help\` for usage` });
    } else {
      deps.err.write(`${bin}: ${e.message}\nRun \`${bin} --help\` for usage.\n`);
    }
    return 2;
  }
  const { command, values } = parsed;
  const isJson = JSON_COMMANDS.includes(command);
  if (values.help) {
    if (isJson) writeJson(command, { ok: true, help: helpText(bin) });
    else deps.out.write(helpText(bin));
    return 0;
  }
  if (values.version) {
    if (isJson) writeJson(command, { ok: true, version: deps.project.pkg.version });
    else deps.out.write(`${deps.project.pkg.version}\n`);
    return 0;
  }
  const childEnv = scrubEnv(deps.env);
  // Grows as secrets are learned (stdin, wizard answers) so every error path can redact them.
  const redactValues = collectSecretValues(deps.env, "");
  const research = deps.project.pkg.version.includes("-");
  if (research && values.name?.trim().toLowerCase() === "postie" && ["setup", "deploy", "secrets"].includes(command)) {
    const message = "Prereleases cannot modify the stable postie Worker";
    if (isJson) writeJson(command, { ok: false, error: message }); else deps.err.write(`${bin}: ${message}\n`);
    return 2;
  }
  const targetName = values.name ?? (research ? "postie-research" : undefined);
  const ctx = {
    redactValues,
    run: (cmd, opts = {}) => deps.runner(cmd, { redactValues, ...opts, env: childEnv }),
    env: deps.env,
    stdinText: "",
    projectDir: deps.project.dir,
    wranglerCmd: deps.wranglerCmd,
    nameFlag: targetName,
    workerName: targetName ?? deps.project.workerName,
    areas: values.areas,
    research,
    nodeVersion: deps.nodeVersion,
    platform: deps.platform,
    fetch: deps.fetch,
    sleep: deps.sleep,
    detect: deps.detect,
    pkg: deps.project.pkg,
    userAgent: `${bin}-setup/${deps.project.pkg.version}`,
  };
  if (command === "setup") {
    const io = deps.makeIo();
    try {
      return await runWizard(ctx, io);
    } catch (e) {
      deps.err.write(`${bin}: ${redact(e?.message ?? e, redactValues)}\n`);
      return 1;
    } finally {
      io.close?.();
    }
  }
  let result;
  let code;
  try {
    if (values.stdin) {
      ctx.stdinText = await deps.readStdin();
      redactValues.push(...collectSecretValues({}, ctx.stdinText));
    }
    [result, code] = await COMMANDS[command](ctx, values);
  } catch (e) {
    const message = redact(e?.message ?? String(e), redactValues);
    result = e instanceof ValidationError
      ? { ok: false, error: message, next_action: "Fix the argument and re-run" }
      : { ok: false, error: message, next_action: "Run `check` and fix the first failure, then re-run; if it keeps failing, report this error text" };
    code = 1;
  }
  writeJson(command, result);
  return code;
}
