#!/usr/bin/env node
// Runs the live cases against a deployed test server with disposable accounts. See docs/live-tests.md.
import { mkdir, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { parseArgs } from "node:util";
import { Account, Stopped } from "./account.mjs";
import * as calendar from "./cases/calendar.mjs";
import * as chat from "./cases/chat.mjs";
import * as contacts from "./cases/contacts.mjs";
import * as copy from "./cases/copy.mjs";
import * as docs from "./cases/docs.mjs";
import * as files from "./cases/files.mjs";
import * as gates from "./cases/gates.mjs";
import * as mail from "./cases/mail.mjs";
import * as sheets from "./cases/sheets.mjs";
import * as slides from "./cases/slides.mjs";
import * as tasks from "./cases/tasks.mjs";
import { AREA_IDS, checkManageUrl, isLeftover, LiveError, newRunId, PREFIX, readConfig, Refusal, Report } from "./lib.mjs";
import { McpClient } from "./mcp.mjs";

const CASES = [mail, calendar, files, contacts, tasks, docs, sheets, slides, chat];
// Office files are found and removed through the files area.
const SWEPT = [mail, calendar, files, contacts, tasks];
const classOf = (error) => (error instanceof LiveError ? error.cls : "unexpected_error");

/** Linked accounts and what each may do. An account that is not on the allow-list is left out entirely. */
async function discover(run, report) {
  const discovery = async (tool, args) => {
    const reply = await run.client.callTool(tool, args, true);
    if (!reply.ok) throw new LiveError(reply.cls);
    return reply.data;
  };
  const { accounts: linked, manage_url } = await discovery("list_accounts", {});
  checkManageUrl(manage_url, run.cfg.hosts, run.cfg.denied);

  const answered = (tool) => report.add({ tool, provider: "server", area: "server", outcome: "pass" });
  answered("list_accounts");
  const states = new Map(), toolsByArea = {};
  for (const area of AREA_IDS) {
    const status = await discovery("postie_status", { area });
    for (const entry of status.areas[0]?.accounts ?? []) {
      states.set(entry.account, { ...states.get(entry.account), ...entry.tools });
      toolsByArea[area] = Object.keys(entry.tools ?? {});
    }
  }

  answered("postie_status");

  const accounts = [];
  linked.forEach((a, i) => {
    const address = a.email.toLowerCase();
    if (!run.cfg.addresses.has(address)) {
      report.add({ tool: "list_accounts", provider: a.provider, area: "server", outcome: "skipped", cls: "account_not_allowed", account: i + 1 });
      return;
    }
    accounts.push(new Account(run, { alias: a.alias, address, provider: a.provider, index: i + 1, states: states.get(a.alias) ?? {} }));
  });
  for (const account of accounts) account.peers = accounts;
  return { accounts, linked: linked.length, toolsByArea };
}

/** Removes what earlier runs left behind. Only names made by a run that started at least two hours ago are touched. */
async function sweep(accounts, report) {
  for (const area of SWEPT) for (const t of accounts) {
    t.area = area.area;
    const { found, removed } = await t.purge(await area.find(t), (name) => isLeftover(name), "sweep");
    report.sweep.found += found;
    report.sweep.removed += removed;
    report.sweep.left += found - removed;
  }
}

async function runArea(area, accounts) {
  for (const t of accounts) {
    for (const account of accounts) account.area = area.area;
    t.noteUnavailable(area.tools);
    try {
      await area.run(t);
    } catch (error) {
      if (error instanceof Stopped) throw error;
      t.note("case", "fail", classOf(error));
    } finally {
      await t.finish();
    }
    t.noteNotReached(area.tools);
  }
}

async function runCases(accounts, linked, toolsByArea, report) {
  for (const area of CASES) {
    await runArea(area, accounts);
    for (const t of accounts) t.noteNotReached(area.lateTools ?? []);
  }
  await mail.searchAll(accounts, linked);
  await copy.run(accounts);
  for (const t of accounts) await gates.run(t, toolsByArea);
}

export async function main(env, argv) {
  const { values } = parseArgs({ args: argv, options: { report: { type: "string" } } });
  const cfg = readConfig(env);
  const runId = newRunId();
  const report = new Report(runId);
  const control = { stopped: false };
  const stop = () => { if (!control.stopped) console.error("Stopping. Test items are being removed first."); control.stopped = true; };
  process.on("SIGINT", stop);
  process.on("SIGTERM", stop);

  const connected = (outcome, cls = null, ms = 0) => report.add({ tool: "connect", provider: "server", area: "server", outcome, cls, ms });
  try {
    const client = new McpClient(cfg);
    const started = Date.now();
    await client.signIn();
    report.version = await client.initialize(cfg.expectVersion);
    const listed = await client.listTools();
    report.tools = listed.map((t) => t.name);
    connected("pass", null, Date.now() - started);

    const run = { client, report, cfg, control, prefix: PREFIX + runId, tools: new Map(listed.map((t) => [t.name, t])) };
    const { accounts, linked, toolsByArea } = await discover(run, report);
    if (!accounts.length) connected("blocked", "no_test_accounts");
    else {
      await sweep(accounts, report);
      await runCases(accounts, linked, toolsByArea, report);
    }
  } catch (error) {
    connected("fail", classOf(error));
  }

  if (values.report) {
    const path = resolve(values.report);
    await mkdir(dirname(path), { recursive: true });
    await writeFile(path, `${JSON.stringify(report.json(), null, 2)}\n`);
  }
  console.log(report.summary());
  return report.exitCode();
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  main(process.env, process.argv.slice(2)).then((code) => { process.exitCode = code; }, (error) => {
    console.error(error instanceof Refusal ? `Refused to start: ${error.cls}` : `Failed: ${classOf(error)}`);
    process.exitCode = error instanceof Refusal ? 3 : 1;
  });
}
