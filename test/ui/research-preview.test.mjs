import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { once } from "node:events";
import test from "node:test";

test("research preview starts with synthetic accounts, rejects a second instance and shuts down", { timeout: 90_000 }, async () => {
  const env = Object.fromEntries(["PATH", "HOME", "TMPDIR", "SYSTEMROOT"].filter(key => process.env[key]).map(key => [key, process.env[key]]));
  env.POSTIE_TEST_PORTS = "1";
  const start = () => spawn(process.execPath, ["scripts/research-preview.mjs"], { env, stdio: ["ignore", "pipe", "pipe"] });
  const child = start();
  let output = "";
  child.stdout.on("data", chunk => { output += chunk; });
  child.stderr.on("data", chunk => { output += chunk; });
  try {
    const deadline = Date.now() + 60_000;
    while (!output.includes("Nine-area synthetic read checks passed")) {
      if (child.exitCode !== null || child.signalCode !== null) throw new Error(`Preview exited: ${output}`);
      if (Date.now() > deadline) throw new Error(`Preview did not become ready: ${output}`);
      await new Promise(resolve => setTimeout(resolve, 100));
    }
    const state = await (await fetch("http://127.0.0.1:18791/api/state")).json();
    assert.equal(state.demo, true);
    assert.deepEqual(state.accounts.map(account => account.alias).sort(), ["google", "microsoft"]);
    assert.deepEqual(state.areas.map(area => area.id).sort(), ["calendar", "chat", "contacts", "docs", "files", "mail", "sheets", "slides", "tasks"]);
    const person = await fetch("http://127.0.0.1:18791/mcp/smart", {
      method: "POST", headers: { "content-type": "application/json", accept: "application/json, text/event-stream" },
      body: JSON.stringify({ jsonrpc: "2.0", id: 2, method: "tools/call", params: { name: "find_person", arguments: { name: "John Smith" } } }),
    });
    const packet = (await person.text()).split("\n").find(line => line.startsWith("data:"))?.slice(5);
    const found = JSON.parse(JSON.parse(packet).result.content[0].text);
    assert.equal(found.person.email, "john.smith@example.test");
    assert.deepEqual(found.mail.map(thread => thread.account).sort(), ["google", "microsoft"]);
    assert.ok(found.appointments.some(event => event.event_id === "meeting"));
    assert.ok(found.files.some(file => file.file_id === "demo-doc"));
    assert.ok(found.files.some(file => file.file_id === "demo-sheet"));
    assert.equal(found.partial, true);
    const response = await fetch("http://127.0.0.1:18791/mcp", {
      method: "POST", headers: { "content-type": "application/json", accept: "application/json, text/event-stream" },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name: "send_draft", arguments: { account: "google", draft_id: "demo-draft" } } }),
    });
    const body = await response.text();
    assert.match(body, /Delivery, sharing and calendar changes are disabled in the local preview/);
    const other = start();
    let otherOutput = "";
    other.stderr.on("data", chunk => { otherOutput += chunk; });
    const [code] = await once(other, "exit");
    assert.notEqual(code, 0);
    assert.match(otherOutput, /port 18791 is already in use/i);
  } finally {
    if (child.exitCode === null && child.signalCode === null) {
      const exited = once(child, "exit");
      child.kill("SIGTERM");
      await exited;
    }
  }
  await assert.rejects(fetch("http://127.0.0.1:18791/api/state", { signal: AbortSignal.timeout(1000) }));
});
