export async function health(fetcher = fetch, base = "http://127.0.0.1:8791", report = console.log) {
  let failures = 0;
  async function check(name, action) {
    const start = Date.now();
    try { await action(); report(`PASS ${name} ${Date.now() - start}ms`); }
    catch (error) { failures++; const message = String(error instanceof Error ? error.message : error).replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]/g, " ").slice(0, 160); report(`FAIL ${name} ${Date.now() - start}ms: ${message}`); }
  }
  async function request(path, init) {
    if (base !== "http://127.0.0.1:8791" && base !== "http://127.0.0.1:18791") throw new Error("Health checks require the local demo");
    const controller = new AbortController();
    let timer;
    let reader;
    const timeout = new Promise((_, reject) => { timer = setTimeout(() => { controller.abort(); reject(new Error("Request timed out")); }, 3000); });
    const action = (async () => {
      const response = await fetcher(`${base}${path}`, { ...init, redirect: "manual", signal: controller.signal });
      if (!response.ok || response.redirected) throw new Error(`HTTP ${response.status}`);
      if (Number(response.headers.get("content-length") ?? 0) > 1_000_000) throw new Error("Response exceeds size limit");
      reader = response.body?.getReader();
      let size = 0;
      let text = "";
      const decoder = new TextDecoder();
      while (reader) {
        const { value, done } = await reader.read();
        if (done) break;
        size += value.length;
        if (size > 1_000_000) throw new Error("Response exceeds size limit");
        text += decoder.decode(value, { stream: true });
      }
      return text + decoder.decode();
    })();
    try { return await Promise.race([action, timeout]); }
    finally { clearTimeout(timer); controller.abort(); if (reader) void reader.cancel().catch(() => {}); }
  }
  async function rpc(method, params = {}) {
    const text = await request("/mcp", { method: "POST", headers: { "content-type": "application/json", accept: "application/json, text/event-stream" }, body: JSON.stringify({ jsonrpc: "2.0", id: 1, method, params }) });
    const payload = JSON.parse(text.includes("data:") ? text.split("\n").find((line) => line.startsWith("data:"))?.slice(5) ?? "" : text);
    if (payload.error || payload.result?.isError || !payload.result) throw new Error(payload.error?.message ?? payload.result?.content?.[0]?.text ?? "Missing MCP result");
    return payload.result;
  }
  await check("accounts page", async () => {
    const html = await request("/");
    if (!html.toLowerCase().includes("<html")) throw new Error("Not an HTML page");
    await request("/api/setup");
  });
  await check("account state", async () => {
    const state = JSON.parse(await request("/api/state"));
    for (const provider of ["google", "microsoft"]) {
      const account = state.accounts?.find((item) => item.provider === provider);
      if (!account || ["mail", "calendar", "files", "contacts", "tasks", "chat", "sheets", "slides", "docs"].some((id) => !account.areas?.some((area) => area.id === id && area.state === "on"))) throw new Error(`${provider} account or area missing`);
    }
  });
  const reads = {
    mail: { name: "list_labels" }, calendar: { name: "list_calendars" }, files: { name: "list_folder" },
    contacts: { name: "list_contact_groups" }, tasks: { name: "list_task_lists" },
    chat: { name: "list_chat_spaces", expected: "Demo chat" },
    sheets: { name: "get_workbook", args: { workbook_id: "demo-sheet" }, expected: "Demo workbook" },
    slides: { name: "get_presentation", args: { presentation_id: "demo-slides" }, expected: "Demo presentation" },
    docs: { name: "get_document", args: { document_id: "demo-doc" }, expected: "Demo document" },
  };
  await check("MCP tools/list", async () => {
    const result = await rpc("tools/list");
    for (const { name } of Object.values(reads)) if (!result.tools?.some((tool) => tool.name === name)) throw new Error(`Missing ${name}`);
  });
  for (const provider of ["google", "microsoft"]) for (const [area, { name, args, expected }] of Object.entries(reads)) {
    await check(`${provider} ${area}`, async () => {
      const result = await rpc("tools/call", { name, arguments: { account: provider, ...args } });
      if (expected && !JSON.stringify(result).includes(expected)) throw new Error("Expected demo data missing");
    });
  }
  return failures;
}

if (typeof process !== "undefined" && process.argv?.[1]?.endsWith("/health.mjs")) {
  const base = process.env.POSTIE_TEST_PORTS === "1" ? "http://127.0.0.1:18791" : undefined;
  process.exitCode = (await health(fetch, base)) ? 1 : 0;
}
