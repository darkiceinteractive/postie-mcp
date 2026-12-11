import { normUrl, readInputs, collectSecretValues, clip } from "./validate.mjs";
import { MIN_NODE, nodeVersionOk, nodeVersionMessage } from "../node-check.mjs";
import { wr, extractWorkersUrl, loginState } from "./wrangler.mjs";
import { googleSteps, GOOGLE_SCOPES, GCLOUD_NOTE } from "./google.mjs";
import { microsoftSteps, MICROSOFT_SCOPES, MICROSOFT_OPTIONAL_SCOPES } from "./microsoft.mjs";
import { applySecrets } from "./secrets.mjs";
import { verifyServer } from "./verify.mjs";
import { listClients, isConnectorUrl } from "./clients.mjs";

export const KV_BINDING = "OAUTH_KV";

// One wording for the deploy plan and the deploy failure hint.
export const KV_WORDING = `Deploy creates the ${KV_BINDING} KV namespace itself. If deploy fails naming that binding, re-run deploy; ` +
  `if it persists, run \`wrangler kv namespace create ${KV_BINDING}\` and add the id to wrangler.jsonc.`;

const step = (name, ok, extra) => ({ name, ok, ...extra });
const firstFix = (checks, fallback) => checks.find((c) => !c.ok)?.fix ?? fallback;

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

export async function cmdCheck(ctx) {
  const checks = await runChecks(ctx);
  const bad = checks.some((c) => !c.ok);
  return [{ ok: !bad, checks, next_action: firstFix(checks, "Run deploy, then google-steps, then secrets") }, bad ? 1 : 0];
}

export function cmdGoogleSteps(ctx, args) {
  const url = normUrl(args.url);
  const { redirects, domain, steps } = googleSteps(url);
  const all = [...steps.map((s) => ({ ...s, who: s.n === 1 ? "agent_with_approval" : "human" })),
    { n: steps.length + 1, who: "human", title: "Hand the client ID and secret to the secrets step, by environment variable or stdin only",
      detail: "Export GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET and OWNER_EMAILS (comma-separated addresses allowed to sign in) in the shell that runs `secrets`, " +
        "or pipe them as JSON with `secrets --stdin`. Never paste them into chat or a file in a repository." }];
  return [{ ok: true, url, redirect_uris: redirects, authorized_domain: domain, scopes: [...GOOGLE_SCOPES], steps: all,
    human_only_steps: all.filter((s) => s.who === "human").map((s) => s.n), gcloud: GCLOUD_NOTE,
    next_action: "Person completes the human steps, then exports the three values and runs `secrets`" }, 0];
}

export function cmdMicrosoftSteps(ctx, args) {
  const url = normUrl(args.url);
  const { redirect, steps } = microsoftSteps(url);
  const all = [...steps.map((s) => ({ ...s, who: "human" })),
    { n: steps.length + 1, who: "human", title: "Paste the client ID and secret value on the accounts page",
      console: `${url}/`,
      detail: "Sign in as the owner, then fill in Add a Microsoft account. To keep them as server secrets instead, set MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET " +
        "with `wrangler secret put`. Never paste them into chat or a file in a repository." }];
  return [{ ok: true, url, redirect_uri: redirect, scopes: [...MICROSOFT_SCOPES], optional_scopes: [...MICROSOFT_OPTIONAL_SCOPES], steps: all,
    human_only_steps: all.map((s) => s.n),
    next_action: "Person completes the steps, then adds Microsoft accounts on the accounts page" }, 0];
}

export async function cmdSecrets(ctx, args) {
  const supplied = readInputs(ctx.env, ctx.stdinText);
  return applySecrets(ctx, supplied, { rotate: Boolean(args["rotate-token-key"]) });
}

export function deployPlan(ctx) {
  return [`wrangler deploy${ctx.nameFlag ? ` --name ${ctx.nameFlag}` : ""}  (from ${ctx.projectDir})`, KV_WORDING];
}

export async function cmdDeploy(ctx, args) {
  const plan = deployPlan(ctx);
  if (!args.yes) {
    return [{ ok: false, ran: false, will_do: plan, error: "deploy changes a real Cloudflare account and needs the person's approval",
      next_action: "Show will_do to the person, get a clear yes, then re-run with --yes" }, 1];
  }
  // Redaction only: another command's invalid secret values must not make a deploy fail.
  const secretValues = collectSecretValues(ctx.env, ctx.stdinText);
  const d = await wr(ctx, ["deploy"]);
  if (d.code !== 0) {
    return [{ ok: false, done: [], error: clip(d.stderr || d.stdout, secretValues),
      next_action: `Fix the wrangler error, then re-run deploy --yes. ${KV_WORDING} With several Cloudflare accounts set CLOUDFLARE_ACCOUNT_ID` }, 1];
  }
  const url = extractWorkersUrl(d.stdout + d.stderr);
  return [{ ok: true, done: ["wrangler deploy"], url,
    next_action: url ? `Run google-steps --url ${url}, then secrets, then verify --url ${url}`
      : "URL not found in wrangler output; read it from the Cloudflare dashboard, then run google-steps and verify" }, 0];
}

export async function cmdVerify(ctx, args) {
  const url = normUrl(args.url);
  const checks = await verifyServer(url, { fetch: ctx.fetch, userAgent: ctx.userAgent });
  const bad = checks.some((c) => !c.ok);
  return [{ ok: !bad, url, checks, next_action: firstFix(checks, `Run connect --url ${url}`) }, bad ? 1 : 0];
}

export async function cmdDoctor(ctx, args) {
  const url = normUrl(args.url);
  const chk = await runChecks(ctx);
  const ver = await verifyServer(url, { fetch: ctx.fetch, userAgent: ctx.userAgent });
  const steps = [...chk.map((c) => ["check:" + c.name, c]), ...ver.map((c) => ["verify:" + c.name, c])];
  const first = steps.find(([, c]) => !c.ok);
  return [{ ok: !first, url, check: chk, verify: ver, first_broken: first ? first[0] : null,
    next_action: first ? first[1].fix : "Everything passes. Run connect to add it to your clients" }, first ? 1 : 0];
}

export function connectInfo(ctx, url) {
  const mcp = `${url}/mcp`;
  const name = ctx.workerName;
  return {
    mcp_url: mcp,
    claude_ai: ["Open claude.ai or Claude Desktop and go to Customize, Connectors, Add, Add custom connector.",
      `Enter a name (for example Postie) and the connector URL: ${mcp}`,
      "Click Continue, then Add, then Connect.",
      `Sign in with an address listed in OWNER_EMAILS, then link each Gmail account in the web UI at ${url}/ (the owner sign-in only proves who you are).`],
    claude_code_args: ["claude", "mcp", "add", "--transport", "http", name, mcp],
    claude_code: `claude mcp add --transport http ${name} ${mcp}`,
    claude_code_then: "run /mcp and authenticate",
    codex: { command: `codex mcp add ${name} --url ${mcp}`, login: `codex mcp login ${name}`, config_toml: `[mcp_servers.${name}]\nurl = "${mcp}"` },
  };
}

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

export const COMMANDS = {
  check: cmdCheck, "google-steps": cmdGoogleSteps, "microsoft-steps": cmdMicrosoftSteps, secrets: cmdSecrets, deploy: cmdDeploy,
  verify: cmdVerify, doctor: cmdDoctor, connect: cmdConnect,
};
