// Sets the server's secrets with `wrangler secret put`, passing each value on stdin and never as an argument.
// Each name ends up set, replaced, kept or rotated. TOKEN_KEY is replaced only on request, because that forces every linked account to be linked again.
import { SECRET_NAMES, REQUIRED_FROM_USER, genKey, clip } from "./validate.mjs";
import { wr, parseSecretNames, isWorkerMissing, errorReason } from "./wrangler.mjs";

// Wording for refusing to replace an existing TOKEN_KEY without --rotate-token-key.
export const ROTATE_MSG = "TOKEN_KEY already exists. Replacing it makes every stored refresh token unreadable, so every linked account must be linked again";
export const ROTATE_ACTION = "Drop the TOKEN_KEY value to keep the existing key, or pass --rotate-token-key and then link every account again";

// The Deploy button sets only SETUP_CODE and the server seals its own key. A TOKEN_KEY secret would override that one.
const setUpInBrowser = (names) => names.has("SETUP_CODE") && !names.has("TOKEN_KEY");

const rotateSteps = (ctx) => `set ${REQUIRED_FROM_USER.join(", ")} in the environment and run \`npx ${ctx.pkg.name} secrets --rotate-token-key${ctx.nameFlag ? ` --name ${ctx.nameFlag}` : ""}\``;
const ROTATE_COST = "every linked account must then be linked again, and saved Microsoft and Zoho app secrets and webhook signing secrets can no longer be read";

/** The failure for an existing Worker with these secret names, or null when it may be changed. Without a TOKEN_KEY among them the server may keep its own. */
export function setupRefusal(ctx, names, rotate = false) {
  if (rotate || names.has("TOKEN_KEY")) return null;
  if (setUpInBrowser(names)) {
    return {
      ok: false,
      error: "This server was set up in the browser, and its token key is kept on the server. The installer must not set a new one, so no secrets were set",
      next_action: `To update it, sync your GitHub copy of the project and let Cloudflare redeploy it. To replace the key anyway, ${rotateSteps(ctx)}: ${ROTATE_COST}`,
    };
  }
  return {
    ok: false,
    error: "This Worker already exists, but its secrets do not show how it was set up. There is no TOKEN_KEY among them, so the server may keep its own. The installer must not set a new one, so no secrets were set",
    next_action: "To keep this installation, update it the way it was set up: after a setup in the browser, sync your GitHub copy of the project and let Cloudflare redeploy it. " +
      "If its settings in the Cloudflare dashboard show SETUP_CODE or TOKEN_KEY as plain text, save that one as type Secret with the same value, so the installer can recognise it. " +
      `To install a separate server, pass an unused name with --name. If this Worker was never set up, or to replace its key anyway, ${rotateSteps(ctx)}: ${ROTATE_COST}`,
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

/**
 * Sets the TOKEN_KEY of a Worker that deploy has just created, so that its secret list shows how it was set up even when setup stops here.
 * Returns { ok: true, set } with `set` false when the key was there already, or { ok: false, result } with a ready-to-print failure.
 * `refused` means that the Worker was set up already, so another deploy is refused as well.
 */
export async function setFirstKey(ctx, key = genKey()) {
  ctx.redactValues?.push(key);
  // Read again, because the list before the deploy can miss a Worker that is there.
  const listed = await listSecrets(ctx, [key]);
  if (listed.ok && listed.names.size) {
    const refusal = setupRefusal(ctx, listed.names);
    return refusal ? { ok: false, refused: true, result: refusal } : { ok: true, set: false };
  }
  if (!listed.ok) {
    return { ok: false, noWorker: listed.noWorker, result: { ok: false, error: `The installer could not check whether the Worker is there and has a TOKEN_KEY: ${listed.result.error}`,
      next_action: "Fix that, then run this again. It looks at the Worker first and says what to do" } };
  }
  const r = await wr(ctx, ["secret", "put", "TOKEN_KEY"], { input: key });
  if (r.code === 0) return { ok: true, set: true };
  return { ok: false, result: { ok: false, error: `The Worker was created, but its TOKEN_KEY was not set: ${clip(r.stderr || r.stdout, [key])}`,
    next_action: `Fix that, then ${rotateSteps(ctx)}. A new Worker has no linked accounts, so nothing is lost` } };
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
  const refusal = setupRefusal(ctx, names, rotate);
  if (refusal) return [refusal, 1];
  if ("TOKEN_KEY" in supplied && names.has("TOKEN_KEY") && !rotate) {
    return [{ ok: false, error: ROTATE_MSG, next_action: ROTATE_ACTION }, 1];
  }
  const toPut = {};
  const report = {};
  const missing = [];
  for (const n of SECRET_NAMES) {
    if (n in supplied) {
      toPut[n] = supplied[n];
      report[n] = names.has(n) ? "replaced" : "set";
    } else if (n === "TOKEN_KEY" && rotate) {
      toPut[n] = genKey();
      redactValues.push(toPut[n]);
      report[n] = "rotated";
    } else if (names.has(n)) {
      report[n] = "kept";
    } else {
      report[n] = "missing";
      missing.push(n);
    }
  }
  // A key kept on the server is replaced too, although wrangler never listed it.
  if (!names.has("TOKEN_KEY")) report.TOKEN_KEY = "rotated";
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
