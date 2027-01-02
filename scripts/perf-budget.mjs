#!/usr/bin/env node
// Measures the local Worker with synthetic providers on free loopback ports and fails when a limit in perf-budgets.json is broken.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import http from "node:http";
import { createRequire } from "node:module";
import { createServer } from "node:net";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { gzipSync } from "node:zlib";
import { build } from "esbuild";

const root = fileURLToPath(new URL("../", import.meta.url));
process.chdir(root);
// Miniflare is what `wrangler dev` runs on. Used directly so that the Worker can be bundled with free ports.
const { Miniflare, convertV4MiniflareOptions } = createRequire(createRequire(import.meta.url).resolve("wrangler/package.json"))("miniflare");

const COLD_STARTS = 5, LATENCY_SAMPLES = 200, SEQUENTIAL_MINIMUM = 500, CONCURRENCY = 50, WAVES = 4;
const reads = {
  mail: ["list_labels"], calendar: ["list_calendars"], files: ["list_folder"], contacts: ["list_contact_groups"],
  tasks: ["list_task_lists"], chat: ["list_chat_spaces"], sheets: ["get_workbook", { workbook_id: "demo-sheet" }],
  slides: ["get_presentation", { presentation_id: "demo-slides" }], docs: ["get_document", { document_id: "demo-doc" }],
};
const INITIALIZE = ["initialize", { protocolVersion: "2025-11-25", capabilities: {}, clientInfo: { name: "perf-budget", version: "1" } }];
const LIST = ["tools/list", {}];

const spec = JSON.parse(await readFile("scripts/perf-budgets.json", "utf8"));
const limits = Object.fromEntries(Object.entries(spec.budgets).map(([name, limit]) => [name, process.env.CI && name.endsWith("_ms") ? limit * spec.ci_time_factor : limit]));
const config = JSON.parse(await readFile("wrangler.jsonc", "utf8"));
const bundle = await readFile("dist/worker.js").catch(() => { throw new Error("dist/worker.js is missing. Run npm run build:selfhost first, or use npm run perf."); });

const metrics = [];
const measure = (name, value) => metrics.push({ name, value: Math.round(value * 100) / 100 });
const percentile = (values, q) => [...values].sort((a, b) => a - b)[Math.ceil(values.length * q) - 1];

async function freePort() {
  const server = createServer();
  await new Promise((done, fail) => { server.once("error", fail); server.listen(0, "127.0.0.1", done); });
  const { port } = server.address();
  await new Promise((done) => server.close(done));
  return port;
}

await mkdir(".wrangler", { recursive: true });
const scratch = resolve(await mkdtemp(".wrangler/perf-"));
const agent = new http.Agent({ keepAlive: true, maxSockets: CONCURRENCY });
let fake, worker, origin, id = 0;

function send(path, { method = "POST", body, keep = agent } = {}) {
  return new Promise((done, fail) => {
    const start = performance.now();
    const headers = body ? { "content-type": "application/json", accept: "application/json, text/event-stream", "accept-encoding": "identity" } : {};
    const request = http.request(origin + path, { agent: keep, method, headers, timeout: 15_000 }, (response) => {
      const chunks = [];
      response.on("data", (chunk) => chunks.push(chunk));
      response.on("error", fail);
      response.on("end", () => done({ status: response.statusCode, type: String(response.headers["content-type"]), bytes: Buffer.concat(chunks), ms: performance.now() - start }));
    });
    request.on("timeout", () => request.destroy(new Error(`timed out: ${path}`)));
    request.on("error", fail);
    request.end(body);
  });
}

async function rpc(path, [method, params], keep) {
  const requestId = ++id;
  const response = await send(path, { body: JSON.stringify({ jsonrpc: "2.0", id: requestId, method, params }), keep });
  const text = response.bytes.toString("utf8");
  assert.equal(response.status, 200, `${method} ${path}: HTTP ${response.status} ${text.slice(0, 200)}`);
  const messages = response.type.startsWith("text/event-stream")
    ? text.split(/\r?\n/).filter((line) => line.startsWith("data:") && line.length > 6).map((line) => JSON.parse(line.slice(5)))
    : [JSON.parse(text)];
  const reply = messages.find((message) => message.id === requestId);
  assert.ok(reply?.result && !reply.error && !reply.result.isError, `${method} ${path}: ${JSON.stringify(reply?.error ?? reply?.result).slice(0, 200)}`);
  return { ...response, result: reply.result };
}

try {
  const fakePath = join(scratch, "fake-server.mjs"), workerPath = join(scratch, "worker.js");
  await build({ entryPoints: ["scripts/fake-server.ts"], bundle: true, platform: "node", format: "esm", packages: "external", outfile: fakePath, logLevel: "warning" });
  fake = spawn(process.execPath, [fakePath], { env: { PATH: process.env.PATH, POSTIE_FAKE_PORT: "0" }, stdio: ["ignore", "pipe", "inherit"] });
  const fakePort = await new Promise((done, fail) => {
    let out = "";
    const timer = setTimeout(() => fail(new Error("The fake provider did not start")), 30_000);
    fake.stdout.on("data", (data) => {
      out += data;
      const match = /listening on (\d+)/.exec(out);
      if (match) { clearTimeout(timer); done(match[1]); }
    });
    fake.on("exit", () => fail(new Error("The fake provider exited")));
  });

  const port = await freePort();
  origin = `http://127.0.0.1:${port}`;
  const fakeOrigin = `http://127.0.0.1:${fakePort}`;
  // Demo mode trusts only origins fixed at build time, so the measuring bundle swaps in the ports chosen for this run.
  let swapped = false;
  await build({
    entryPoints: ["src/index.ts"], bundle: true, format: "esm", platform: "neutral", conditions: ["workerd", "worker", "browser"],
    mainFields: ["module", "main"], external: ["cloudflare:*", "node:*"], target: "es2022", outfile: workerPath, logLevel: "warning",
    plugins: [{ name: "perf-origins", setup(b) {
      b.onLoad({ filter: /[\\/]src[\\/]demo-origins\.ts$/ }, () => {
        swapped = true;
        return { loader: "ts", contents: `export const demoOrigin = "${origin}";\nexport const fakeOrigin = "${fakeOrigin}";\n` };
      });
    } }],
  });
  assert.ok(swapped, "src/demo-origins.ts was not found in the bundle");

  const startWorker = async () => {
    const instance = new Miniflare(convertV4MiniflareOptions({
      host: "127.0.0.1", port, name: "postie", modules: true, scriptPath: workerPath,
      compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
      durableObjects: { HUB: { className: "Hub", useSQLite: true } }, kvNamespaces: ["OAUTH_KV"],
      serviceBindings: { ASSETS: () => new Response("Not found", { status: 404 }) },
      bindings: {
        DEMO_MODE: "1", OWNER_EMAILS: "owner@example.test", TOKEN_KEY: Buffer.from(Array.from({ length: 32 }, (_, i) => i)).toString("base64"),
        PUBLIC_URL: origin, ZOHO_CLIENT_ID: "",
        GOOGLE_CLIENT_ID: "test-client.apps.googleusercontent.com", GOOGLE_CLIENT_SECRET: "fake-google-secret",
        MICROSOFT_CLIENT_ID: "11111111-2222-3333-4444-555555555555", MICROSOFT_CLIENT_SECRET: "fake-entra-secret-value",
        GMAIL_API_BASE: `${fakeOrigin}/gmail`, GOOGLE_API_BASE: `${fakeOrigin}/gapi`, GOOGLE_OAUTH_BASE: `${fakeOrigin}/oauth`,
        GOOGLE_AUTH_URL: `${fakeOrigin}/auth`, MICROSOFT_LOGIN_BASE: `${fakeOrigin}/mslogin`, GRAPH_API_BASE: `${fakeOrigin}/graph`,
        CHAT_API_BASE: `${fakeOrigin}/chat`,
      },
    }));
    await instance.ready;
    return instance;
  };

  const cold = [];
  for (let i = 0; i < COLD_STARTS; i++) {
    const start = performance.now();
    worker = await startWorker();
    await rpc("/mcp", INITIALIZE, false);
    cold.push(performance.now() - start);
    await worker.dispose();
    worker = undefined;
  }
  measure("cold_start_ms", percentile(cold, 0.5));

  worker = await startWorker();
  const setup = await send("/__demo/setup");
  assert.equal(setup.status, 200, "demo accounts were not created");
  const areas = JSON.parse((await send("/api/state", { method: "GET" })).bytes.toString("utf8")).areas.map((area) => area.id);
  const connectors = ["/mcp", "/mcp/smart", ...areas.map((area) => `/mcp/${area}`)];

  for (const path of connectors) {
    for (const [label, call] of [["initialize", INITIALIZE], ["tools_list", LIST]]) {
      const { bytes } = await rpc(path, call);
      measure(`${label}_bytes ${path}`, bytes.length);
      measure(`${label}_gzip_bytes ${path}`, gzipSync(bytes).length);
    }
  }
  measure("bundle_bytes", bundle.length);
  measure("bundle_gzip_bytes", gzipSync(bundle).length);

  for (const [label, path, call] of [
    ["initialize", "/mcp", INITIALIZE], ["tools_list", "/mcp", LIST],
    ["list_labels", "/mcp/mail", ["tools/call", { name: "list_labels", arguments: { account: "google" } }]],
  ]) {
    for (let i = 0; i < 20; i++) await rpc(path, call);
    const times = [];
    for (let i = 0; i < LATENCY_SAMPLES; i++) times.push((await rpc(path, call)).ms);
    measure(`${label}_p50_ms`, percentile(times, 0.5));
    measure(`${label}_p95_ms`, percentile(times, 0.95));
  }

  const mix = connectors.flatMap((path) => [[path, INITIALIZE], [path, LIST]]);
  for (const area of areas) {
    assert.ok(reads[area], `no stability read for the ${area} area: add one to scripts/perf-budget.mjs`);
    const [name, args] = reads[area];
    for (const account of ["google", "microsoft"]) mix.push([`/mcp/${area}`, ["tools/call", { name, arguments: { ...args, account } }]]);
  }
  const failures = [];
  const attempt = async ([path, call]) => {
    try { return (await rpc(path, call)).ms; }
    catch (error) { failures.push(error.message); return undefined; }
  };
  // Whole rounds of one fixed mix, so the first and last quarters compare like with like.
  const rounds = Math.ceil(SEQUENTIAL_MINIMUM / mix.length), quarter = Math.max(1, Math.floor(rounds / 4)) * mix.length;
  const sequential = [];
  for (let round = 0; round < rounds; round++) for (const item of mix) sequential.push(await attempt(item));
  const median = (times) => percentile(times.filter((ms) => ms !== undefined), 0.5);
  measure("latency_drift_factor", median(sequential.slice(-quarter)) / median(sequential.slice(0, quarter)));
  const concurrent = [];
  for (let wave = 0; wave < WAVES; wave++) concurrent.push(...await Promise.all(Array.from({ length: CONCURRENCY }, (_, i) => attempt(mix[(wave * CONCURRENCY + i) % mix.length]))));
  const answered = concurrent.filter((ms) => ms !== undefined);
  if (answered.length) measure("concurrent_p95_ms", percentile(answered, 0.95));
  measure("errors", failures.length);

  for (const metric of metrics) {
    metric.budget = limits[metric.name] ?? null;
    metric.ok = metric.budget !== null && metric.value <= metric.budget;
  }
  // A limit nothing measures is stale: a renamed or removed connector must not pass unnoticed.
  for (const name of Object.keys(limits)) if (!metrics.some((metric) => metric.name === name)) metrics.push({ name, value: null, budget: limits[name], ok: false });

  const width = Math.max(...metrics.map((metric) => metric.name.length));
  console.log(`${"metric".padEnd(width)} ${"measured".padStart(10)} ${"budget".padStart(10)}  result`);
  for (const { name, value, budget, ok } of metrics) {
    console.log(`${name.padEnd(width)} ${String(value ?? "none").padStart(10)} ${String(budget ?? "none").padStart(10)}  ${ok ? "ok" : "BREACH"}`);
  }
  const breaches = metrics.filter((metric) => !metric.ok);
  const report = {
    ok: !breaches.length, node: process.version, platform: `${process.platform}-${process.arch}`, date: new Date().toISOString(),
    requests: { latency_each: LATENCY_SAMPLES, sequential: sequential.length, concurrent: concurrent.length, concurrency: CONCURRENCY }, metrics, failures: failures.slice(0, 10),
  };
  await writeFile("dist/perf-report.json", `${JSON.stringify(report, null, 2)}\n`);
  console.log(`\n${sequential.length} sequential and ${concurrent.length} concurrent (${CONCURRENCY} at a time) requests, ${failures.length} errors. Report: dist/perf-report.json`);
  for (const message of failures.slice(0, 5)) console.log(`error: ${message}`);
  console.log(breaches.length ? `${breaches.length} budget(s) broken` : "All budgets met");
  process.exitCode = breaches.length ? 1 : 0;
} finally {
  agent.destroy();
  await worker?.dispose();
  fake?.kill();
  await rm(scratch, { recursive: true, force: true });
}
