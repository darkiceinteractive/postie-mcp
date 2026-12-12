export async function health(fetcher = fetch, base = "http://127.0.0.1:8791", report = console.log) {
  let failures = 0;
  async function check(name, action) {
    const start = Date.now();
    try { await action(); report(`PASS ${name} ${Date.now() - start}ms`); }
    catch (error) { failures++; report(`FAIL ${name} ${Date.now() - start}ms: ${error instanceof Error ? error.message : error}`); }
  }
  async function request(path, init) {
    const response = await fetcher(`${base}${path}`, init);
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return response;
  }
  async function rpc(method, params = {}) {
    const response = await request("/mcp", { method: "POST", headers: { "content-type": "application/json", accept: "application/json, text/event-stream" }, body: JSON.stringify({ jsonrpc: "2.0", id: 1, method, params }) });
    const text = await response.text();
    const payload = JSON.parse(text.includes("data:") ? text.split("\n").find((line) => line.startsWith("data:"))?.slice(5) ?? "" : text);
    if (payload.error || payload.result?.isError || !payload.result) throw new Error(payload.error?.message ?? payload.result?.content?.[0]?.text ?? "Missing MCP result");
    return payload.result;
  }
  await check("accounts page", async () => {
    const html = await (await request("/")).text();
    if (!html.toLowerCase().includes("<html")) throw new Error("Not an HTML page");
    await request("/api/setup");
  });
  await check("account state", async () => {
    const state = await (await request("/api/state")).json();
    for (const provider of ["google", "microsoft"]) {
      const account = state.accounts?.find((item) => item.provider === provider);
      if (!account || ["mail", "calendar", "files", "contacts", "tasks"].some((id) => !account.areas?.some((area) => area.id === id && area.state === "on"))) throw new Error(`${provider} account or area missing`);
    }
  });
  const reads = { mail: "list_labels", calendar: "list_calendars", files: "list_folder", contacts: "list_contact_groups", tasks: "list_task_lists" };
  await check("MCP tools/list", async () => {
    const result = await rpc("tools/list");
    for (const name of Object.values(reads)) if (!result.tools?.some((tool) => tool.name === name)) throw new Error(`Missing ${name}`);
  });
  for (const provider of ["google", "microsoft"]) for (const [area, name] of Object.entries(reads)) {
    await check(`${provider} ${area}`, () => rpc("tools/call", { name, arguments: { account: provider } }));
  }
  return failures;
}

if (typeof process !== "undefined" && process.argv?.[1]?.endsWith("/health.mjs")) process.exitCode = (await health()) ? 1 : 0;
