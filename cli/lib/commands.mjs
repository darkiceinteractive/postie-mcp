// One handler per JSON subcommand (check, deploy, google-steps, microsoft-steps, zoho-steps, secrets, verify, doctor, connect).
// Each handler returns [result, exitCode]; main.mjs prints the result as the one JSON object. next_action tells the agent or person what to do next.
// No secret value may appear in a result. wizard.mjs reuses runChecks, deployPlan and connectInfo for the guided setup.
import { normUrl, readInputs, collectSecretValues, validateValue, clip } from "./validate.mjs";
import { MIN_NODE, nodeVersionOk, nodeVersionMessage } from "../node-check.mjs";
import { wr, extractWorkersUrl, loginState } from "./wrangler.mjs";
import { googleSteps, CALENDAR_SCOPES, FILES_SCOPES, CONTACTS_SCOPES, GCLOUD_NOTE } from "./google.mjs";
import { microsoftSteps, MICROSOFT_SCOPES, MICROSOFT_OPTIONAL_SCOPES, MICROSOFT_CALENDAR_SCOPES, MICROSOFT_FILES_SCOPES, MICROSOFT_CONTACTS_SCOPES, MICROSOFT_TASKS_SCOPES } from "./microsoft.mjs";
import { zohoSteps, ZOHO_SCOPES, ZOHO_OPTIONAL_SCOPES } from "./zoho.mjs";
import { applySecrets, setupRefusal, listSecrets, setFirstKey } from "./secrets.mjs";
import { verifyServer } from "./verify.mjs";
import { listClients, isConnectorUrl } from "./clients.mjs";

/** The KV binding the server keeps its OAuth data in. Deploy creates the namespace. */
export const KV_BINDING = "OAUTH_KV";

// One wording for the deploy plan and the deploy failure hint.
export const KV_WORDING = `Deploy creates the ${KV_BINDING} KV namespace itself. If deploy fails naming that binding, re-run deploy; ` +
  `if it persists, run \`wrangler kv namespace create ${KV_BINDING}\` and add the id to wrangler.jsonc.`;

// One check result. `fix` text is what the person is told when ok is false.
const step = (name, ok, extra) => ({ name, ok, ...extra });
const firstFix = (checks, fallback) => checks.find((c) => !c.ok)?.fix ?? fallback;

/** Node, wrangler and Cloudflare login checks, as [{ name, ok, fix, ... }]. The login check is skipped when wrangler itself is missing. */
export async function runChecks(ctx) {
  const checks = [];
  checks.push(step("node", nodeVersionOk(ctx.nodeVersion), { found: ctx.nodeVersion, required: MIN_NODE, fix: nodeVersionMessage(ctx.nodeVersion) }));
  const v = await wr(ctx, ["--version"]);
  const have = v.code === 0;
  checks.push(step("wrangler", have, {
    found: have ? v.stdout.trim().split("\n").pop() || null : null,
    fix: `Wrangler ships with this package but was not found. Reinstall it with \`npx ${ctx.pkg.name}@latest\`, or run \`npm install\` in your clone of the project`,
  }));
  if (have) {
    checks.push(step("wrangler_login", await loginState(ctx), {
      fix: "Run `wrangler login` (opens a browser), or set CLOUDFLARE_API_TOKEN and CLOUDFLARE_ACCOUNT_ID",
    }));
  }
  return checks;
}

/** `check`: runs the checks and exits 1 if any failed. */
export async function cmdCheck(ctx) {
  const checks = await runChecks(ctx);
  const bad = checks.some((c) => !c.ok);
  return [{ ok: !bad, checks, next_action: firstFix(checks, "Run deploy, then google-steps, then secrets") }, bad ? 1 : 0];
}

/** `google-steps`: console steps for the given URL. Step 1 is marked agent_with_approval and the rest human; a final step covers handing over the secrets. */
export function cmdGoogleSteps(ctx, args) {
  const url = normUrl(args.url);
  const { redirects, domain, steps } = googleSteps(url, ctx.areas);
  const all = [...steps.map((s) => ({ ...s, who: s.n === 1 ? "agent_with_approval" : "human" })),
    { n: steps.length + 1, who: "human", title: "Hand the client ID and secret to the secrets step, by environment variable or stdin only",
      detail: "Export GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET and OWNER_EMAILS (comma-separated addresses allowed to sign in) in the shell that runs `secrets`, " +
        "or pipe them as JSON with `secrets --stdin`. Never paste them into chat or a file in a repository." }];
  return [{ ok: true, url, redirect_uris: redirects, authorized_domain: domain, scopes: steps[4].values.Scopes,
    calendar_scopes: !ctx.areas || ctx.areas.includes("calendar") ? [...CALENDAR_SCOPES] : [],
    files_scopes: !ctx.areas || ctx.areas.includes("files") ? [...FILES_SCOPES] : [],
    contacts_scopes: !ctx.areas || ctx.areas.includes("contacts") ? [...CONTACTS_SCOPES] : [], steps: all,
    human_only_steps: all.filter((s) => s.who === "human").map((s) => s.n), gcloud: GCLOUD_NOTE,
    next_action: "Person completes the human steps, then exports the three values and runs `secrets`" }, 0];
}

/** `microsoft-steps`: every step is for the person. The Microsoft app details go in on the accounts page, not through this CLI. */
export function cmdMicrosoftSteps(ctx, args) {
  const url = normUrl(args.url);
  const { redirect, steps } = microsoftSteps(url);
  const all = [...steps.map((s) => ({ ...s, who: "human" })),
    { n: steps.length + 1, who: "human", title: "Paste the client ID and secret value on the accounts page",
      console: `${url}/`,
      detail: "Sign in as the owner, then choose Add an account, then Microsoft, and fill in the form. To keep them as server secrets instead, set MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET " +
        "with `wrangler secret put`. Never paste them into chat or a file in a repository." }];
  return [{ ok: true, url, redirect_uri: redirect, scopes: [...MICROSOFT_SCOPES], optional_scopes: [...MICROSOFT_OPTIONAL_SCOPES, ...MICROSOFT_CONTACTS_SCOPES, ...MICROSOFT_TASKS_SCOPES], calendar_scopes: [...MICROSOFT_CALENDAR_SCOPES], files_scopes: [...MICROSOFT_FILES_SCOPES], steps: all,
    human_only_steps: all.map((s) => s.n),
    next_action: "Person completes the steps, then adds Microsoft accounts on the accounts page" }, 0];
}

/** `zoho-steps`: every step is for the person. The Zoho client details go in on the accounts page, not through this CLI. */
export function cmdZohoSteps(ctx, args) {
  const url = normUrl(args.url);
  const { redirect, steps } = zohoSteps(url);
  const all = [...steps.map((s) => ({ ...s, who: "human" })),
    { n: steps.length + 1, who: "human", title: "Paste the client ID and secret on the accounts page",
      console: `${url}/`,
      detail: "Sign in as the owner, then choose Add an account, then Zoho, and fill in the form. To keep them as server secrets instead, set ZOHO_CLIENT_ID and ZOHO_CLIENT_SECRET " +
        "with `wrangler secret put`. Never paste them into chat or a file in a repository." }];
  return [{ ok: true, url, redirect_uri: redirect, scopes: [...ZOHO_SCOPES], optional_scopes: [...ZOHO_OPTIONAL_SCOPES], steps: all,
    human_only_steps: all.map((s) => s.n),
    next_action: "Person completes the steps, then adds Zoho accounts on the accounts page" }, 0];
}

/** `secrets`: validates values from the environment and stdin, then sets them with applySecrets. */
export async function cmdSecrets(ctx, args) {
  const supplied = readInputs(ctx.env, ctx.stdinText);
  return applySecrets(ctx, supplied, { rotate: Boolean(args["rotate-token-key"]) });
}

/** What deploy will run, as lines of text. Shown to the person before they approve. */
export function deployPlan(ctx) {
  const selection = ctx.areas ? `--var POSTIE_AREAS:${ctx.areas.join(",")}` : "--areas REQUIRED";
  return [`wrangler deploy${ctx.nameFlag ? ` --name ${ctx.nameFlag}` : ""} ${selection}  (from ${ctx.projectDir})`, `This deploy can replace an existing Worker named ${ctx.workerName}; omitted areas will be disabled.`,
    "A new Worker also gets a TOKEN_KEY secret, the key that encrypts stored sign-ins.", KV_WORDING];
}

/** `deploy`: without --yes it only returns the plan and exits 1. With --yes it checks for an existing server, runs wrangler deploy, gives a new Worker its TOKEN_KEY and returns the workers.dev URL if one is printed. */
export async function cmdDeploy(ctx, args) {
  const plan = deployPlan(ctx);
  if (!ctx.areas) return [{ ok: false, ran: false, will_do: plan, error: "Select all areas to retain using --areas before deploying; the existing selection is unknown.",
    next_action: "Review the existing Worker configuration, then provide the full area list or all with --areas" }, 1];
  if (!args.yes) {
    return [{ ok: false, ran: false, will_do: plan, error: "deploy changes a real Cloudflare account and needs the person's approval",
      next_action: "Show will_do to the person, get a clear yes, then re-run with --yes" }, 1];
  }
  if (ctx.research && !args["allow-replace"]) return [{ ok: false, ran: false, will_do: plan, error: "This may replace an existing Worker. Review the target and add --allow-replace to confirm." }, 1];
  // Redaction only: another command's invalid secret values must not make a deploy fail.
  const secretValues = collectSecretValues(ctx.env, ctx.stdinText);
  // As in the guided setup: a Worker that does not exist yet cannot be listed, and that is the only failure that is safe to deploy after.
  const before = await listSecrets(ctx, secretValues);
  if (!before.ok && !before.noWorker) {
    return [{ ok: false, ran: false, will_do: plan, error: `Nothing was deployed, because deploy could not check for an existing server and its secrets: ${before.result.error}`,
      next_action: "Fix that, then re-run deploy --yes. For a login problem run `wrangler login`. With several Cloudflare accounts, set CLOUDFLARE_ACCOUNT_ID" }, 1];
  }
  const refusal = before.ok && setupRefusal(ctx, before.names);
  if (refusal) return [{ ...refusal, ran: false }, 1];
  const ownKey = before.noWorker && ctx.env.TOKEN_KEY ? validateValue("TOKEN_KEY", ctx.env.TOKEN_KEY) : undefined;
  const d = await wr(ctx, ["deploy", "--var", `POSTIE_AREAS:${ctx.areas.join(",")}`]);
  if (d.code !== 0) {
    // wrangler can fail after it has created the Worker, and the next run has to recognise that one.
    const first = before.noWorker ? await setFirstKey(ctx, ownKey) : { ok: true };
    // The key comes first, because another deploy is refused until the Worker has one.
    const keyless = first.ok || first.noWorker ? "" : `${first.result.error}. ${first.result.next_action}`;
    return [{ ok: false, done: first.set ? ["wrangler secret put TOKEN_KEY"] : [], error: clip(d.stderr || d.stdout, secretValues),
      next_action: first.refused ? keyless : `${keyless ? `${keyless}. After that, fix` : "Fix"} the wrangler error, then re-run deploy --yes. ${KV_WORDING} With several Cloudflare accounts set CLOUDFLARE_ACCOUNT_ID` }, 1];
  }
  const url = extractWorkersUrl(d.stdout + d.stderr);
  const done = ["wrangler deploy"];
  if (before.noWorker) {
    const first = await setFirstKey(ctx, ownKey);
    if (!first.ok) return [{ ...first.result, done, url }, 1];
    if (first.set) done.push("wrangler secret put TOKEN_KEY");
  }
  return [{ ok: true, done, url,
    next_action: url ? `Run google-steps --url ${url} --areas ${ctx.areas.join(",")}, then secrets, then verify --url ${url}`
      : "URL not found in wrangler output; read it from the Cloudflare dashboard, then run google-steps and verify" }, 0];
}

/** `verify`: live checks of a running server. */
export async function cmdVerify(ctx, args) {
  const url = normUrl(args.url);
  const checks = await verifyServer(url, { fetch: ctx.fetch, userAgent: ctx.userAgent });
  const bad = checks.some((c) => !c.ok);
  return [{ ok: !bad, url, checks, next_action: firstFix(checks, `Run connect --url ${url}`) }, bad ? 1 : 0];
}

/** `doctor`: `check` then `verify`, with the first failing step named in first_broken. */
export async function cmdDoctor(ctx, args) {
  const url = normUrl(args.url);
  const chk = await runChecks(ctx);
  const ver = await verifyServer(url, { fetch: ctx.fetch, userAgent: ctx.userAgent });
  const steps = [...chk.map((c) => ["check:" + c.name, c]), ...ver.map((c) => ["verify:" + c.name, c])];
  const first = steps.find(([, c]) => !c.ok);
  return [{ ok: !first, url, check: chk, verify: ver, first_broken: first ? first[0] : null,
    installer_version: ctx.pkg.version,
    compare_version: `This is the version of the installer, not of the server. To see what the server runs, sign in at ${url}/ and look at the bottom of the page, or ask for postie_status. Postie 0.3.0 and earlier do not show the server version here. If the server is older than the installer, update it the way it was set up`,
    next_action: first ? first[1].fix : "Everything passes. Run connect to add it to your clients" }, first ? 1 : 0];
}

/** How to add the server to each client. The guided setup also uses claude_code_args, to run the command for the person. */
export function connectInfo(ctx, url) {
  const mcp = `${url}/mcp`;
  const name = ctx.workerName;
  return {
    mcp_url: mcp,
    claude_ai: ["Open claude.ai or Claude Desktop and go to Customize, Connectors, Add, Add custom connector.",
      `Enter a name (for example Postie) and the connector URL: ${mcp}`,
      "Click Continue, then Add, then Connect.",
      `Sign in with an address listed in OWNER_EMAILS, then link each account in the web UI at ${url}/ (the owner sign-in only proves who you are).`],
    claude_code_args: ["claude", "mcp", "add", "--transport", "http", name, mcp],
    claude_code: `claude mcp add --transport http ${name} ${mcp}`,
    claude_code_then: "run /mcp and authenticate",
    codex: { command: `codex mcp add ${name} --url ${mcp}`, login: `codex mcp login ${name}`, config_toml: `[mcp_servers.${name}]\nurl = "${mcp}"` },
  };
}

/** `connect`: prints connectInfo without claude_code_args, which is only for the wizard. */
export function cmdConnect(ctx, args) {
  const url = normUrl(args.url);
  const { claude_code_args, ...info } = connectInfo(ctx, url);
  // normUrl allows http on localhost and a bracketed IPv6 host for local testing. Client commands are only built for an address that passes the stricter check.
  const clients = isConnectorUrl(info.mcp_url) ? listClients(ctx.detect, ctx.workerName, info.mcp_url) : [];
  const next_action = clients.length
    ? "Show the person the detected clients and ask which to connect. For each one they approve, run its add_command, then its login_command, then read out its manual_steps. If it has no add_command, the person does the manual_steps first. For command line tools use clients and do not also run claude_code or codex, or the connector is added twice. They do every sign-in with the owner address. Then call list_accounts"
    : "clients is empty: client commands are only built for an https address with a plain host name, and this is a local test address. Use claude_ai, claude_code and codex instead. They do every sign-in with the owner address. Then call list_accounts";
  return [{ ok: true, ...info, clients, human_only: ["Every sign-in and consent click above is done by the person."], next_action }, 0];
}

/** Handlers by subcommand name. `setup` is not here: main.mjs runs the wizard for it. */
export const COMMANDS = {
  check: cmdCheck, "google-steps": cmdGoogleSteps, "microsoft-steps": cmdMicrosoftSteps, "zoho-steps": cmdZohoSteps, secrets: cmdSecrets, deploy: cmdDeploy,
  verify: cmdVerify, doctor: cmdDoctor, connect: cmdConnect,
};
