// Sets the server's secrets with `wrangler secret put`, passing each value on stdin and never as an argument.
// Each name ends up set, replaced, kept, generated or rotated. TOKEN_KEY is replaced only on request, because that forces every linked account to be linked again.
import { SECRET_NAMES, GENERATED, genKey, clip } from "./validate.mjs";
import { wr, parseSecretNames } from "./wrangler.mjs";

// Wording for refusing to replace an existing TOKEN_KEY without --rotate-token-key.
export const ROTATE_MSG = "TOKEN_KEY already exists. Replacing it makes every stored refresh token unreadable, so every linked account must be linked again";
export const ROTATE_ACTION = "Drop the TOKEN_KEY value to keep the existing key, or pass --rotate-token-key and then link every account again";

/** { ok: true, names: Set } or { ok: false, result } with a ready-to-print failure. Fails closed. */
export async function listSecrets(ctx, redactValues = []) {
  const r = await wr(ctx, ["secret", "list", "--format", "json"]);
  if (r.code !== 0) {
    return { ok: false, result: { ok: false, error: "could not list existing secrets: " + clip(r.stderr || r.stdout, redactValues),
      next_action: "Run `check` and fix the first failure (usually `wrangler login`, or the Worker is not deployed yet)" } };
  }
  const names = parseSecretNames(r.stdout);
  if (names === null) {
    return { ok: false, result: { ok: false, error: "could not read the output of `wrangler secret list`, so existing secrets are unknown and nothing was set",
      next_action: "Run `wrangler secret list --format json` in the project folder, check it prints a JSON array, update wrangler if it does not, then re-run secrets" } };
  }
  return { ok: true, names };
}

/** Set secrets by stdin, never argv. Returns [result, exitCode]. `supplied` is already validated. */
export async function applySecrets(ctx, supplied, { rotate = false, existing, url } = {}) {
  const redactValues = Object.values(supplied);
  let names = existing;
  if (!names) {
    const l = await listSecrets(ctx, redactValues);
    if (!l.ok) return [l.result, 1];
    names = l.names;
  }
  if ("TOKEN_KEY" in supplied && names.has("TOKEN_KEY") && !rotate) {
    return [{ ok: false, error: ROTATE_MSG, next_action: ROTATE_ACTION }, 1];
  }
  const toPut = {};
  const report = {};
  const missing = [];
  // A name that was not supplied and is not already set is generated if it is in GENERATED, otherwise reported as missing.
  for (const n of SECRET_NAMES) {
    if (n in supplied) {
      toPut[n] = supplied[n];
      report[n] = names.has(n) ? "replaced" : "set";
    } else if (n === "TOKEN_KEY" && rotate && names.has(n)) {
      toPut[n] = genKey();
      redactValues.push(toPut[n]);
      report[n] = "rotated";
    } else if (names.has(n)) {
      report[n] = "kept";
    } else if (GENERATED.includes(n)) {
      toPut[n] = genKey();
      redactValues.push(toPut[n]);
      report[n] = "generated";
    } else {
      report[n] = "missing";
      missing.push(n);
    }
  }
  // Check everything is available before the first put.
  if (missing.length) {
    return [{ ok: false, secrets: report, missing,
      next_action: `Export ${missing.join(", ")} in the environment (or pipe JSON on stdin with --stdin) and re-run secrets` }, 1];
  }
  for (const [n, v] of Object.entries(toPut)) {
    const r = await wr(ctx, ["secret", "put", n], { input: v });
    if (r.code !== 0) {
      report[n] = "failed";
      return [{ ok: false, secrets: report, error: clip(r.stderr || r.stdout, redactValues),
        next_action: `Fix the wrangler error, then re-run secrets; ${n} and later names were not set` }, 1];
    }
  }
  const tokenChanged = report.TOKEN_KEY === "rotated" || (report.TOKEN_KEY === "replaced");
  const verify = url ? `verify --url ${url}` : "verify with --url set to the Worker URL printed by deploy";
  return [{ ok: true, worker: ctx.workerName, secrets: report,
    next_action: tokenChanged
      ? `TOKEN_KEY was replaced: every linked Gmail account must be linked again in the web UI. Then run ${verify}`
      : `Run ${verify}` }, 0];
}
