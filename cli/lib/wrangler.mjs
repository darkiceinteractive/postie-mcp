// Every wrangler call and every reading of wrangler output lives here.
// Parsing is defensive: output that cannot be read gives null or a fallback, never a guess that looks like an empty answer.
/**
 * Every wrangler call goes through here so --name and the working directory are applied in one place.
 * ctx: { run, wranglerCmd, projectDir, nameFlag }
 */
// --name is added only to these subcommands.
const NAMED = new Set(["deploy", "secret"]);

/** Runs wrangler with `args` in the project folder. Resolves to { code, stdout, stderr }. */
export function wr(ctx, args, opts = {}) {
  const full = [...ctx.wranglerCmd, ...args];
  if (ctx.nameFlag && NAMED.has(args[0])) full.push("--name", ctx.nameFlag);
  return ctx.run(full, { cwd: ctx.projectDir, ...opts });
}

/**
 * Names from `wrangler secret list --format json`, or null when no JSON array of named entries can be found.
 * Banner lines before the array are skipped. Everything from the first line starting with `[` to the end must be
 * exactly one array; anything else is unknown, because a wrong empty answer would regenerate TOKEN_KEY.
 */
export function parseSecretNames(text) {
  const src = text ?? "";
  let pos = 0;
  for (const line of src.split("\n")) {
    if (line.startsWith("[")) {
      let data;
      try {
        data = JSON.parse(src.slice(pos));
      } catch {
        return null;
      }
      if (Array.isArray(data) && data.every((e) => e && typeof e === "object" && typeof e.name === "string")) {
        return new Set(data.map((e) => e.name));
      }
      return null;
    }
    pos += line.length + 1;
  }
  return null;
}

/** True when a `wrangler secret list` that failed says the Worker does not exist, in wrangler's own words or by the API codes it reads that from. */
export function isWorkerMissing(result) {
  return /Worker "[^"]+" not found|\[code: (?:10007|10090)\]/.test(`${result.stdout}${result.stderr}`);
}

/** The first error wrangler names and the line that explains it, or all of the text when it names none. A stack trace can follow, so the end of the text is no use. */
export function errorReason(text) {
  const plain = (text ?? "").replace(/\x1b\[[0-9;]*m/g, "");
  const m = /\[ERROR\]\s+(.+)(?:\s*\n[ \t]+(\S.*))?/.exec(plain);
  return m ? [m[1], m[2]].filter(Boolean).map((s) => s.trim()).join(" ") : plain;
}

/** The first workers.dev address in the text, or null. */
export function extractWorkersUrl(text) {
  const m = /https:\/\/[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.workers\.dev/.exec(text ?? "");
  return m ? m[0] : null;
}

/** Text match: plain `wrangler whoami` exits 0 even when logged out. */
export function isLoggedIn(result) {
  const text = `${result.stdout}${result.stderr}`.toLowerCase();
  return result.code === 0 && !text.includes("not authenticated") && !text.includes("not logged in");
}

/**
 * `whoami --json` exits non-zero when logged out, and may also report `loggedIn: false` with exit 0.
 * An older wrangler that rejects the flag, or JSON without a boolean `loggedIn`, falls back to the plain-text match.
 */
export async function loginState(ctx) {
  const j = await wr(ctx, ["whoami", "--json"]);
  if (j.code === 0) {
    let data = null;
    try {
      data = JSON.parse(j.stdout);
    } catch {
      // banner or non-JSON output: use the text check below
    }
    if (data && typeof data.loggedIn === "boolean") return data.loggedIn;
  }
  return isLoggedIn(await wr(ctx, ["whoami"]));
}
