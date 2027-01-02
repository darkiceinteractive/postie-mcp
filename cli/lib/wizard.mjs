// The guided setup behind plain `npx postie-mcp`: deploy, Google console steps, secrets, verify, connect. Text only, no JSON.
// It reuses the checks and step data from commands.mjs and google.mjs. Typed secrets are added to ctx.redactValues so no error path can print them.
import { normUrl, validateValue, REQUIRED_FROM_USER, ValidationError } from "./validate.mjs";
import { wr, extractWorkersUrl } from "./wrangler.mjs";
import { googleSteps } from "./google.mjs";
import { applySecrets, setupRefusal, listSecrets, setFirstKey } from "./secrets.mjs";
import { verifyServer } from "./verify.mjs";
import { runChecks, deployPlan, connectInfo } from "./commands.mjs";
import { AREAS, parseAreas } from "./areas.mjs";

const PROMPTS = {
  GOOGLE_CLIENT_ID: "Client ID",
  GOOGLE_CLIENT_SECRET: "Client secret (input is hidden)",
  OWNER_EMAILS: "Owner email address(es) allowed to sign in, comma-separated",
};

/** The command that opens a URL in the default browser on this platform. */
export function openCommand(platform, url) {
  if (platform === "darwin") return ["open", url];
  if (platform === "win32") return ["rundll32", "url.dll,FileProtocolHandler", url];
  return ["xdg-open", url];
}

/** Run a child that owns the terminal: stop reading input and leave raw mode first, and always take it back. */
async function withTerminal(io, fn) {
  io.suspend?.();
  try {
    return await fn();
  } finally {
    io.resume?.();
  }
}

// An empty answer takes the default.
async function confirm(io, question, defaultYes = true) {
  const a = (await io.ask(`${question} ${defaultYes ? "[Y/n]" : "[y/N]"} `)).trim().toLowerCase();
  return a ? a.startsWith("y") : defaultYes;
}

async function offerOpen(ctx, io, url, what) {
  if (!(await confirm(io, `Open ${what} in your browser?`))) return;
  const r = await ctx.run(openCommand(ctx.platform, url));
  if (r.code !== 0) io.say(`Could not open a browser. Open this yourself: ${url}`);
}

function printValues(io, values) {
  for (const [k, v] of Object.entries(values ?? {})) {
    if (Array.isArray(v)) {
      io.say(`    ${k}:`);
      for (const item of v) io.say(`      ${item}`);
    } else {
      io.say(`    ${k}: ${v}`);
    }
  }
}

// Returns false when setup cannot go on. A missing Cloudflare login offers to run `wrangler login`; any other failed check stops it.
async function ensureReady(ctx, io) {
  let checks = await runChecks(ctx);
  const login = () => checks.find((c) => c.name === "wrangler_login");
  const hardFail = checks.find((c) => !c.ok && c.name !== "wrangler_login");
  if (hardFail) {
    io.say(`Problem: ${hardFail.name}. ${hardFail.fix}`);
    return false;
  }
  if (login() && !login().ok) {
    io.say("You are not logged in to Cloudflare.");
    if (!(await confirm(io, "Run `wrangler login` now? It opens a browser window."))) {
      io.say(`Log in first: ${login().fix}`);
      return false;
    }
    await withTerminal(io, () => wr(ctx, ["login"], { mode: "inherit" }));
    checks = await runChecks(ctx);
    if (!login()?.ok) {
      io.say("Still not logged in. Run `wrangler login`, then run this again.");
      return false;
    }
  }
  io.say("Node and wrangler are ready, and you are logged in to Cloudflare.");
  return true;
}

// Says why and returns true when the server keeps its own key, or may do.
function refusedSetup(ctx, io, names) {
  const refusal = setupRefusal(ctx, names);
  if (refusal) io.say(`${refusal.error}.\n${refusal.next_action}.`);
  return !!refusal;
}

// Returns the server URL, or null if the person declined or deploy failed.
// A new Worker gets its key first. If the URL is not in wrangler's output it asks for it, up to 3 times.
async function deployStep(ctx, io, isNew) {
  io.say("");
  io.say("Step 1: deploy the Worker");
  io.say("  Plan:");
  for (const line of deployPlan(ctx)) io.say(`    ${line}`);
  if (!(await confirm(io, `Deploy to ${ctx.workerName}? Selected areas: ${ctx.areas.join(", ")}. This can replace an existing Worker and disable areas not selected.`, false))) {
    io.say("Nothing was changed.");
    return null;
  }
  const d = await withTerminal(io, () => wr(ctx, ["deploy", "--var", `POSTIE_AREAS:${ctx.areas.join(",")}`], { mode: "tee" }));
  if (d.code !== 0) {
    const first = isNew ? await setFirstKey(ctx) : { ok: true };
    io.say("");
    io.say("Deploy failed (wrangler output is above).");
    if (!first.ok && !first.noWorker) io.say(`${first.result.error}.\n${first.result.next_action}.`);
    if (!first.refused) io.say("Fix the wrangler error, then run setup again. With several Cloudflare accounts, set CLOUDFLARE_ACCOUNT_ID first.");
    return null;
  }
  if (isNew) {
    const first = await setFirstKey(ctx);
    if (!first.ok) {
      io.say(`\n${first.result.error}.\n${first.result.next_action}.`);
      return null;
    }
  }
  let url = extractWorkersUrl(d.stdout + d.stderr);
  for (let attempt = 0; !url && attempt < 3; attempt++) {
    const answer = (await io.ask("Could not find the workers.dev URL in the output. Paste the Worker URL: ")).trim();
    try {
      url = normUrl(answer);
    } catch (e) {
      io.say(e.message);
    }
  }
  if (url) io.say(`\nYour server is at ${url}`);
  return url ?? null;
}

async function googleStep(ctx, io, url) {
  io.say("");
  io.say("Step 2: set up Google sign-in (done in the Google Cloud console, about 10 minutes)");
  const { steps } = googleSteps(url, ctx.areas);
  for (const s of steps) {
    io.say("");
    io.say(`  ${s.n}. ${s.title}`);
    if (s.console) io.say(`     ${s.console}`);
    printValues(io, s.values);
    if (s.detail) io.say(`     ${s.detail}`);
    if (s.console) await offerOpen(ctx, io, s.console, "this page");
    await io.ask("     Press Enter when this step is done. ");
  }
}

// Asks for the Google values. Enter keeps a value that is already set. Each field gets 3 tries; returns null if one runs out.
async function collectValues(ctx, io, names) {
  const supplied = {};
  io.say("");
  io.say("Step 3: enter the Google values (nothing you type here is shown again or written to disk)");
  for (const n of REQUIRED_FROM_USER) {
    const exists = names.has(n);
    const hint = exists ? " (Enter keeps the existing value)" : "";
    let done = false;
    for (let attempt = 0; attempt < 3 && !done; attempt++) {
      const raw = n === "GOOGLE_CLIENT_SECRET" ? await io.askSecret(`  ${PROMPTS[n]}${hint}: `) : await io.ask(`  ${PROMPTS[n]}${hint}: `);
      const answer = raw.trim();
      // Before validation: an invalid answer is still a typed secret if an error is printed later.
      ctx.redactValues?.push(raw, answer);
      if (!answer) {
        if (exists) done = true;
        else io.say(`  ${n} is required.`);
        continue;
      }
      try {
        supplied[n] = validateValue(n, answer);
        done = true;
      } catch (e) {
        if (!(e instanceof ValidationError)) throw e;
        io.say(`  ${e.message}`);
      }
    }
    if (!done) return null;
  }
  return supplied;
}

// Runs the live checks up to 3 times, 3 seconds apart, and prints the last result. Returns true when all pass.
async function verifyStep(ctx, io, url) {
  io.say("");
  io.say("Step 4: checking the live server");
  let checks = [];
  for (let attempt = 0; attempt < 3; attempt++) {
    checks = await verifyServer(url, { fetch: ctx.fetch, userAgent: ctx.userAgent });
    if (checks.every((c) => c.ok)) break;
    if (attempt < 2) await ctx.sleep(3000);
  }
  for (const c of checks) io.say(`  ${c.ok ? "ok  " : "FAIL"} ${c.name}${c.ok ? "" : ": " + c.fix}`);
  return checks.every((c) => c.ok);
}

async function connectStep(ctx, io, url) {
  const info = connectInfo(ctx, url);
  io.say("");
  io.say("Step 5: connect it");
  io.say(`  Connector URL: ${info.mcp_url}`);
  io.say("  claude.ai or Claude Desktop:");
  for (const l of info.claude_ai) io.say(`    ${l}`);
  io.say(`  Claude Code: ${info.claude_code}`);
  io.say(`               then ${info.claude_code_then}`);
  io.say(`  Codex: ${info.codex.command}`);
  io.say(`         then ${info.codex.login}`);
  const claude = await ctx.run(["claude", "--version"]);
  if (claude.code === 0 && (await confirm(io, "Claude Code is installed. Run that command now?", false))) {
    const r = await ctx.run(info.claude_code_args);
    io.say(r.code === 0 ? "  Added. In Claude Code run /mcp and authenticate." : `  That did not work: ${(r.stderr || r.stdout).trim().slice(-300)}`);
  }
  io.say("");
  io.say(`Next, open ${url}/ , sign in with an owner address and add your accounts.`);
  await offerOpen(ctx, io, `${url}/`, "the account page");
}

/** The guided setup. Returns an exit code. */
export async function runWizard(ctx, io) {
  io.say(`${ctx.pkg.name} ${ctx.pkg.version}: set up your own MCP server for Google, Microsoft and Zoho accounts on Cloudflare`);
  io.say("");
  if (!(await ensureReady(ctx, io))) return 1;
  // A Worker that does not exist yet cannot be listed, and that is the only failure that is safe to deploy after.
  const before = await listSecrets(ctx);
  if (!before.ok && !before.noWorker) {
    io.say("Nothing was deployed, because setup could not check for an existing server and its secrets.");
    io.say(before.result.error);
    io.say("Fix that, then run setup again. For a login problem run `wrangler login`. With several Cloudflare accounts, set CLOUDFLARE_ACCOUNT_ID.");
    return 1;
  }
  if (before.ok && refusedSetup(ctx, io, before.names)) return 1;

  if (!ctx.areas) {
    io.say(`Available areas: ${AREAS.join(", ")}. Enter all for every area. For an existing Worker, include every area you want to keep; unselected areas will be disabled.`);
    for (let attempt = 0; attempt < 3 && !ctx.areas; attempt++) {
      const answer = (await io.ask("Areas to install [mail]: ")).trim() || "mail";
      try { ctx.areas = parseAreas(answer); } catch (error) { io.say(error.message); }
    }
    if (!ctx.areas) return 1;
  }

  const url = await deployStep(ctx, io, before.noWorker);
  if (!url) return 1;

  const listed = await listSecrets(ctx);
  if (!listed.ok) {
    io.say(listed.result.error);
    io.say(listed.result.next_action);
    return 1;
  }
  const names = listed.names;
  if (refusedSetup(ctx, io, names)) return 1;
  const configured = REQUIRED_FROM_USER.every((n) => names.has(n));
  let supplied = {};
  if (!configured || (await confirm(io, "\nGoogle values are already set. Walk through the Google steps and change them?", false))) {
    await googleStep(ctx, io, url);
    supplied = await collectValues(ctx, io, names);
    if (!supplied) {
      io.say("Too many invalid answers. Run setup again.");
      return 1;
    }
  }
  ctx.redactValues?.push(...Object.values(supplied));
  const [result, code] = await applySecrets(ctx, supplied, { existing: names, url });
  if (code !== 0) {
    io.say(`Could not set secrets: ${result.error ?? result.next_action}`);
    return 1;
  }
  for (const [n, s] of Object.entries(result.secrets)) io.say(`  ${n}: ${s}`);

  if (!(await verifyStep(ctx, io, url))) {
    io.say(`\nThe server is not fully working yet. Fix the first failure above, then run: ${ctx.pkg.name} doctor --url ${url}`);
    return 1;
  }
  await connectStep(ctx, io, url);
  io.say("\nSetup complete.");
  return 0;
}
