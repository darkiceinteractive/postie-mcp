// Sets the server's secrets with `wrangler secret put`, passing each value on stdin and never as an argument.
// Each name ends up set, replaced, kept, generated or rotated. TOKEN_KEY is replaced only on request, because that forces every linked account to be linked again.
import { SECRET_NAMES, GENERATED, REQUIRED_FROM_USER, genKey, clip } from "./validate.mjs";
import { wr, parseSecretNames, isWorkerMissing, errorReason } from "./wrangler.mjs";

// Wording for refusing to replace an existing TOKEN_KEY without --rotate-token-key.
export const ROTATE_MSG = "TOKEN_KEY already exists. Replacing it makes every stored refresh token unreadable, so every linked account must be linked again";
export const ROTATE_ACTION = "Drop the TOKEN_KEY value to keep the existing key, or pass --rotate-token-key and then link every account again";

// The Deploy button sets only SETUP_CODE and the server seals its own key. A TOKEN_KEY secret would override that one.
const setUpInBrowser = (names) => names.has("SETUP_CODE") && !names.has("TOKEN_KEY");

/** The failure for a server set up in the browser, or null when secrets may be set. */
export function browserSetupRefusal(ctx, names, rotate = false) {
  if (rotate || !setUpInBrowser(names)) return null;
  const command = `npx ${ctx.pkg.name} secrets --rotate-token-key${ctx.nameFlag ? ` --name ${ctx.nameFlag}` : ""}`;
  return {
    ok: false,
    error: "This server was set up in the browser, and its token key is kept on the server. The installer must not set a new one, so no secrets were set",
    next_action: `To update it, sync your GitHub copy of the project and let Cloudflare redeploy it. To replace the key anyway, set ${REQUIRED_FROM_USER.join(", ")} in the environment and run \`${command}\`: every linked account must then be linked again, and saved Microsoft and Zoho app secrets and webhook signing secrets can no longer be read`,
  };
}

/** { ok: true, names: Set } or { ok: false, result } with a ready-to-print failure, and noWorker true when the Worker does not exist yet. Fails closed. */
export async function listSecrets(ctx, redactValues = []) {
  const r = await wr(ctx, ["secret", "list", "--format", "json"]);
  if (r.code !== 0) {
    return { ok: false, noWorker: isWorkerMissing(r), result: { ok: false, error: "could not list existing secrets: " + clip(errorReason(r.stderr || r.stdout), redactValues),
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
  const refusal = browserSetupRefusal(ctx, names, rotate);
  if (refusal) return [refusal, 1];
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
  // The key kept on the server is replaced too, although wrangler never listed it.
  if (setUpInBrowser(names)) report.TOKEN_KEY = "rotated";
  const notPut = (list) => {
    for (const n of list) report[n] = names.has(n) || (n === "TOKEN_KEY" && setUpInBrowser(names)) ? "kept" : "not set";
  };
  // Check everything is available before the first put.
  if (missing.length) {
    notPut(Object.keys(toPut));
    return [{ ok: false, secrets: report, missing,
      next_action: `Export ${missing.join(", ")} in the environment (or pipe JSON on stdin with --stdin) and re-run secrets` }, 1];
  }
  for (const [i, [n, v]] of Object.entries(toPut).entries()) {
    const r = await wr(ctx, ["secret", "put", n], { input: v });
    if (r.code !== 0) {
      notPut(Object.keys(toPut).slice(i + 1));
      report[n] = "failed";
      return [{ ok: false, secrets: report, error: clip(r.stderr || r.stdout, redactValues),
        next_action: `Fix the wrangler error, then re-run secrets; ${n} and later names were not set` }, 1];
    }
  }
  const tokenChanged = report.TOKEN_KEY === "rotated" || (report.TOKEN_KEY === "replaced");
  const verify = url ? `verify --url ${url}` : "verify with --url set to the Worker URL printed by deploy";
  return [{ ok: true, worker: ctx.workerName, secrets: report,
    next_action: tokenChanged
      ? `TOKEN_KEY was replaced: every linked account must be linked again in the web UI. Then run ${verify}`
      : `Run ${verify}` }, 0];
}
