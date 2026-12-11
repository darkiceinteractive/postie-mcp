import { accessSync, statSync, constants } from "node:fs";
import { delimiter, join } from "node:path";
import { ValidationError, validWorkerName } from "./validate.mjs";

const SIGN_IN = "sign in with the owner address in the browser";

// add and login hold syntax read from each tool's own help output. A tool with no such subcommand gets steps for the person instead.
const CLI_TOOLS = [
  { id: "claude", name: "Claude Code", bin: "claude",
    add: (n, u) => ["claude", "mcp", "add", "--transport", "http", "--scope", "user", n, u],
    login: (n) => ["claude", "mcp", "login", n] },
  { id: "codex", name: "Codex", bin: "codex",
    add: (n, u) => ["codex", "mcp", "add", n, "--url", u],
    login: (n) => ["codex", "mcp", "login", n] },
  { id: "gemini", name: "Gemini CLI", bin: "gemini",
    add: (n, u) => ["gemini", "mcp", "add", "--transport", "http", "--scope", "user", n, u],
    steps: (n) => [`Start gemini and run /mcp auth ${n}, then ${SIGN_IN}.`] },
  { id: "grok", name: "Grok Build", bin: "grok",
    add: (n, u) => ["grok", "mcp", "add", "--transport", "http", n, u],
    steps: (n) => [`Start grok and run /mcps, select ${n} and press i, then ${SIGN_IN}.`] },
  { id: "qwen", name: "Qwen Code", bin: "qwen",
    add: (n, u) => ["qwen", "mcp", "add", "--transport", "http", "--scope", "user", n, u],
    steps: (n) => [`Start qwen. Its documentation says the browser opens the first time it reaches ${n}. Sign in there with the owner address.`] },
  { id: "agy", name: "Antigravity CLI", bin: "agy",
    add: (n, u) => ["agy", "mcp", "add", n, u],
    steps: (n) => [`Start agy and run /mcp, choose ${n}, then ${SIGN_IN}.`] },
  { id: "opencode", name: "OpenCode", bin: "opencode",
    login: (n) => ["opencode", "mcp", "auth", n],
    steps: (n, u) => [`Do this before the sign-in command: run opencode mcp add in a terminal and answer its questions with the name ${n} and the URL ${u}. It has no one-line form.`] },
  { id: "kimi", name: "Kimi Code", bin: "kimi",
    steps: (n, u) => [
      `Start kimi, run /mcp-config and add a server named ${n} with the URL ${u}. The same entry can be written by hand in ~/.kimi-code/mcp.json, under mcpServers: "${n}": {"url": "${u}"}`,
      `In a new kimi session run /mcp-config login ${n}, then ${SIGN_IN}.`] },
];

// Steps come from public help pages. These apps have no command to run.
const APPS = [
  { id: "claude-desktop", name: "Claude desktop", app: "Claude.app",
    steps: (n, u) => ["Open Customize, Connectors, Add, Add custom connector.",
      `Enter a name and the connector URL: ${u}`,
      `Click Continue, then Add, then Connect, and ${SIGN_IN}.`] },
  { id: "claude-duet", name: "Claude Duet", app: "Claude Duet.app",
    steps: () => ["Add the connector in Claude desktop first, on the same account.",
      "This app is reported to use the connectors of that account. It has no documented screen for adding one, so check the connector is listed here."] },
  { id: "kimi-app", name: "Kimi", app: "Kimi.app",
    steps: (n, u) => [`If this is the Kimi Code desktop app, it reads ~/.kimi-code/mcp.json, the same file as the kimi command line tool. Under mcpServers add "${n}": {"url": "${u}"}, restart the app, then ${SIGN_IN}.`,
      "The Kimi chat app has no documented screen for adding a connector."] },
  { id: "grok-bot", name: "Grok Bot", app: "Grok Bot.app",
    steps: (n, u) => [`Tell it: Add a custom MCP server called ${n} at ${u}`,
      `Choose Add it, then Authorize on the connect card, ${SIGN_IN} and choose Allow access.`,
      "Check it is listed under Settings, Plugins, Yours."] },
  { id: "gemini-app", name: "Gemini", app: "Gemini.app",
    steps: (n, u) => ["Open gemini.google.com, then Settings, Connected Apps, Custom apps, Add a custom app.",
      `Enter the MCP server URL ${u} and choose Next. At the sign-in, pick the owner address.`,
      "Google offers custom apps to personal accounts in the US, in English, with history switched on."] },
  { id: "chatgpt", name: "ChatGPT", app: "ChatGPT.app",
    steps: (n, u) => [`Its documentation says this app shares connector settings with the codex command line tool. If codex is connected, check ${n} is listed here.`,
      `On the web: open chatgpt.com/plugins, choose the plus, then Add custom MCP server. Enter the Server URL ${u}, choose the authentication, tick I understand and want to continue, then Create as a plugin.`] },
];

/** The address goes into command lines, so it must be an https /mcp URL made only of shell-inert characters. */
export function isConnectorUrl(mcpUrl) {
  return typeof mcpUrl === "string" && /^https:\/\/[a-z0-9.-]+(:[0-9]{1,5})?\/mcp$/.test(mcpUrl);
}

export function checkConnectorUrl(mcpUrl) {
  if (!isConnectorUrl(mcpUrl)) {
    throw new ValidationError("the connector address must be an https URL ending in /mcp, with no spaces or shell characters");
  }
  return mcpUrl;
}

/**
 * One entry per known AI tool. detect: { hasBinary(file), hasApp(bundleName) }, both answering true or false.
 * Commands are returned to be shown and run by someone else: nothing here starts a process or writes a file.
 */
export function listClients(detect, name, mcpUrl) {
  const url = checkConnectorUrl(mcpUrl);
  if (!validWorkerName(name)) throw new ValidationError("the connector name must be letters, digits, hyphens and underscores, not starting with a hyphen");
  const entry = (tool, kind, detected) => {
    const out = { id: tool.id, name: tool.name, kind, detected };
    if (!detected) return out;
    for (const [key, make] of [["add", tool.add], ["login", tool.login]]) {
      if (!make) continue;
      const args = make(name, url);
      out[`${key}_command`] = args.join(" ");
      out[`${key}_args`] = args;
    }
    if (tool.steps) out.manual_steps = tool.steps(name, url);
    return out;
  };
  return [
    ...CLI_TOOLS.map((t) => entry(t, "cli", Boolean(detect.hasBinary(t.bin)))),
    ...APPS.map((t) => entry(t, "app", Boolean(detect.hasApp(t.app)))),
  ];
}

function executableFile(path) {
  try {
    accessSync(path, constants.X_OK);
    return statSync(path).isFile();
  } catch {
    return false;
  }
}

function present(path) {
  try {
    accessSync(path);
    return true;
  } catch {
    return false;
  }
}

/** Looks at file names on PATH and in /Applications only: it starts nothing, opens no other tool's files and uses no network. */
export function realDetect({ env = process.env, platform = process.platform, appsDir = "/Applications" } = {}) {
  const dirs = String(env.PATH ?? "").split(delimiter).filter(Boolean);
  const exts = platform === "win32" ? [".exe", ".cmd", ".bat", ""] : [""];
  return {
    hasBinary: (file) => dirs.some((d) => exts.some((x) => executableFile(join(d, file + x)))),
    hasApp: (bundle) => platform === "darwin" && present(join(appsDir, bundle)),
  };
}
