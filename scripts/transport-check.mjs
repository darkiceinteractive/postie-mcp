import http from "node:http";
import { readFileSync } from "node:fs";
import assert from "node:assert/strict";
import { gunzipSync } from "node:zlib";

// This checker talks only to the local demo and only invokes read-only tools.
const origin = process.env.POSTIE_TEST_PORTS === "1" ? "http://127.0.0.1:18791" : "http://127.0.0.1:8791";
const limit = 4_000_000, deadline = 8000, samples = 48, concurrency = 4;
const agent = new http.Agent({ keepAlive: true, maxSockets: concurrency });
const sockets = new Set();
const areas = ["mail", "calendar", "files", "contacts", "tasks", "chat", "sheets", "slides", "docs"];
const reads = {
  mail: { name: "list_labels", marker: /INBOX/i },
  calendar: { name: "list_calendars", marker: /calendar/i },
  files: { name: "list_folder", marker: /Welcome\.txt/ },
  contacts: { name: "list_contact_groups", marker: { google: /myContacts/, microsoft: /Contacts/ } },
  tasks: { name: "list_task_lists", marker: { google: /My Tasks/, microsoft: /Tasks/ } },
  chat: { name: "list_chat_spaces", marker: /demo.chat/i },
  sheets: { name: "get_workbook", arguments: { workbook_id: "demo-sheet" }, marker: /demo.sheet/i },
  slides: { name: "get_presentation", arguments: { presentation_id: "demo-slides" }, marker: /demo.slides/i },
  docs: { name: "get_document", arguments: { document_id: "demo-doc" }, marker: /demo.doc/i },
};
const emit = (event) => process.stdout.write(`${JSON.stringify(event)}\n`);
const sorted = (items) => [...items].sort();
const p = (values, q) => [...values].sort((a, b) => a - b)[Math.ceil(values.length * q) - 1];
const round = (n) => Math.round(n * 100) / 100;

function request(path, body, encoding = "identity", modern = false) {
  assert.ok(path === "/api/state" || /^\/mcp(?:\/(?:all|smart|mail|calendar|files|contacts|tasks|chat|sheets|slides|docs))?$/.test(path));
  const method = body?.method;
  const params = body?.params;
  const payload = body && JSON.stringify({ ...body, params: modern ? { ...params, _meta: {
    "io.modelcontextprotocol/protocolVersion": "2026-07-28",
    "io.modelcontextprotocol/clientInfo": { name: "transport-check", version: "1" },
    "io.modelcontextprotocol/clientCapabilities": {},
  } } : params });
  return new Promise((resolve, reject) => {
    const start = performance.now(); let first; let wire = 0; const chunks = [];
    const req = http.request(origin + path, { agent, method: body ? "POST" : "GET", headers: {
      "accept-encoding": encoding, ...(body ? { "content-type": "application/json", accept: "application/json, text/event-stream",
        ...(modern ? { "mcp-method": method, "mcp-protocol-version": "2026-07-28", ...(method === "tools/call" ? { "mcp-name": params.name } : {}) } : {}) } : {}),
    } }, (res) => {
      res.on("data", (chunk) => { if (first === undefined) first = performance.now() - start; wire += chunk.length; if (wire > limit) req.destroy(new Error("wire byte limit exceeded")); else chunks.push(chunk); });
      res.on("error", reject);
      res.on("end", () => {
        try {
          assert.equal(res.statusCode, 200, `${path}: HTTP ${res.statusCode}`);
          const coding = res.headers["content-encoding"] || "identity";
          assert.ok(["gzip", "identity"].includes(coding), `unexpected coding ${coding}`);
          const bytes = Buffer.concat(chunks), decoded = coding === "gzip" ? gunzipSync(bytes, { maxOutputLength: limit }) : bytes;
          assert.ok(decoded.length <= limit && first !== undefined, "empty or oversized response");
          resolve({ coding, mime: String(res.headers["content-type"] || "").split(";")[0], text: decoded.toString("utf8"), wire, decoded: decoded.length, first, complete: performance.now() - start });
        } catch (error) { reject(error); }
      });
    });
    req.on("socket", (socket) => sockets.add(socket));
    const timer = setTimeout(() => req.destroy(new Error(`deadline exceeded: ${path}`)), deadline);
    req.on("close", () => clearTimeout(timer)); req.on("error", reject); req.end(payload);
  });
}

function rpc(response, id, isCall, modern) {
  let payload;
  if (response.mime === "text/event-stream") {
    assert.equal(modern, false, "modern response should be JSON");
    if (isCall) assert.equal(response.coding, "identity", "tool SSE must not be gzip buffered");
    const frames = response.text.split(/\r?\n\r?\n/).filter(Boolean);
    const events = frames.map(frame => frame.split(/\r?\n/).filter(line => line.startsWith("data:")).map(line => line.slice(5).trimStart()).join("\n")).filter(Boolean).map(JSON.parse);
    payload = events.find(event => event.id === id);
    assert.ok(payload, "missing SSE response frame");
  } else {
    assert.equal(modern, true, "legacy response should be SSE");
    assert.equal(response.mime, "application/json"); payload = JSON.parse(response.text);
  }
  assert.equal(payload.jsonrpc, "2.0"); assert.equal(payload.id, id);
  assert.ok(payload.result && !payload.error && !payload.result.isError, JSON.stringify(payload.error || payload.result).slice(0, 300));
  return payload.result;
}

async function runScenario(label, fn) {
  const results = []; const before = sockets.size;
  for (let i = 0; i < samples; i += concurrency) results.push(...await Promise.all(Array.from({ length: concurrency }, fn)));
  emit({ event: "scenario", label, samples: results.length, wire_bytes: results[0].wire, decoded_bytes: results[0].decoded,
    first_ms: { p50: round(p(results.map(r => r.first), .5)), p95: round(p(results.map(r => r.first), .95)) },
    complete_ms: { p50: round(p(results.map(r => r.complete), .5)), p95: round(p(results.map(r => r.complete), .95)) },
    coding: results[0].coding, mime: results[0].mime, new_connections: sockets.size - before });
}

try {
  const stateResponse = await request("/api/state");
  const state = JSON.parse(stateResponse.text);
  assert.equal(state.demo, true, "demo mode required");
  assert.deepEqual(sorted(state.accounts.map(a => `${a.provider}:${a.sub}:${a.email}:${a.alias}`)), [
    "google:demo-google:google@example.test:google", "microsoft:demo-microsoft:microsoft@example.test:microsoft",
  ], "only the two fake demo accounts are allowed");
  assert.deepEqual(sorted(state.areas.map(a => a.id)), sorted(areas), "unexpected area catalog");
  const catalog = Object.fromEntries(state.areas.map(a => [a.id, sorted(new Set([...a.tools, "list_accounts"]))]));
  catalog.smart = sorted(["list_accounts", "postie_status", "find_person"]);
  catalog.all = sorted(new Set([...state.areas.flatMap(a => [...a.tools, "list_accounts"]), "postie_status", "find_person"]));
  const expectedVersion = JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8")).version;
  const init = await request("/mcp", { jsonrpc: "2.0", id: 0, method: "initialize", params: {
    protocolVersion: "2025-11-25", capabilities: {}, clientInfo: { name: "transport-check", version: "1" },
  } });
  const { serverInfo } = rpc(init, 0, false, false);
  assert.equal(serverInfo.name, "postie");
  assert.equal(serverInfo.version, expectedVersion);
  emit({ event: "preflight", demo: true, version: serverInfo.version, aliases: ["google", "microsoft"], routes: 12, samples, concurrency });
  let id = 0;
  for (const modern of [false, true]) {
    for (const area of ["", "all", "smart", ...areas]) {
      const path = `/mcp${area ? `/${area}` : ""}`; const expected = catalog[area || "all"];
      let baseline;
      for (const encoding of ["identity", "gzip", "gzip;q=0, identity"]) {
        await runScenario(`${modern ? "json" : "sse"}:${path}:list:${encoding}`, async () => {
          const requestId = ++id, result = await request(path, { jsonrpc: "2.0", id: requestId, method: "tools/list", params: {} }, encoding, modern);
          assert.equal(result.coding, encoding === "gzip" ? "gzip" : "identity");
          const tools = rpc(result, requestId, false, modern).tools;
          assert.deepEqual(sorted(tools.map(t => t.name)), expected, `${path} catalog`);
          if (!baseline) baseline = JSON.stringify(tools); else assert.equal(JSON.stringify(tools), baseline, `${path} catalog encoding mismatch`);
          return result;
        });
      }
      if (area === "smart") {
        for (const encoding of ["identity", "gzip", "gzip;q=0, identity"]) {
          await runScenario(`${modern ? "json" : "sse"}:${path}:postie_status:${encoding}`, async () => {
            const requestId = ++id;
            const result = await request(path, { jsonrpc: "2.0", id: requestId, method: "tools/call",
              params: { name: "postie_status", arguments: { area: "contacts" } } }, encoding, modern);
            const status = JSON.parse(rpc(result, requestId, true, modern).content[0].text);
            assert.equal(status.server_connected, true);
            assert.equal(status.connected, true);
            assert.equal(status.areas.length, 1);
            assert.equal(status.areas[0].accounts.length, 2);
            assert.ok(status.areas[0].accounts.every(a => a.tools.search_contacts === "ready"));
            return result;
          });
        }
        continue;
      }
      if (!area || area === "all") continue;
      for (const account of ["google", "microsoft"]) {
        const spec = reads[area]; let baselineRead;
        for (const encoding of ["identity", "gzip", "gzip;q=0, identity"]) {
          await runScenario(`${modern ? "json" : "sse"}:${path}:${spec.name}:${account}:${encoding}`, async () => {
            const requestId = ++id, result = await request(path, { jsonrpc: "2.0", id: requestId, method: "tools/call", params: { name: spec.name, arguments: { ...spec.arguments, account } } }, encoding, modern);
            assert.equal(result.coding, modern && encoding === "gzip" ? "gzip" : "identity");
            const value = rpc(result, requestId, true, modern);
            const data = JSON.parse(value.content[0].text);
            assert.equal(data.account, account);
            assert.match(JSON.stringify(data), spec.marker[account] || spec.marker, `${area} ${account} fixture missing`);
            const actual = JSON.stringify(data);
            if (!baselineRead) baselineRead = actual; else assert.equal(actual, baselineRead, `${area} ${account} encoding mismatch`);
            return result;
          });
        }
      }
    }
  }
  assert.ok(sockets.size <= concurrency, `unexpected connection churn: ${sockets.size} sockets`);
  emit({ event: "complete", ok: true, distinct_connections: sockets.size });
} catch (error) {
  emit({ event: "failure", message: error.message }); process.exitCode = 1;
} finally { agent.destroy(); }
