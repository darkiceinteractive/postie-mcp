// Live checks of a deployed server, used by `verify`, `doctor` and the last step of the guided setup.
// It holds no credentials: it sends one unauthenticated MCP request and a few GETs, so nothing secret can reach its output.
// Per request, in milliseconds.
const TIMEOUT_MS = 10000;

// A short human reason for a failed fetch.
function reason(e) {
  if (e?.name === "TimeoutError" || e?.name === "AbortError") return "timed out";
  return e?.cause?.code || e?.cause?.message || e?.message || "unknown error";
}

/** The five live checks. Returns [{name, ok, fix?, ...}]. Never throws. */
export async function verifyServer(url, { fetch: fetchFn, userAgent, timeoutMs = TIMEOUT_MS }) {
  const checks = [];
  const add = (name, ok, fix, extra = {}) => checks.push({ name, ok, ...(ok ? {} : { fix }), ...extra });
  // Cloudflare answers 403 to some default agents, so always send one.
  const get = async (path, init = {}) => {
    const res = await fetchFn(url + path, {
      redirect: "manual",
      signal: AbortSignal.timeout(timeoutMs),
      ...init,
      headers: { "User-Agent": userAgent, ...(init.headers || {}) },
    });
    return { status: res.status, headers: res.headers, text: (await res.text()).slice(0, 200000) };
  };
  try {
    // An MCP initialize request with no token. A correctly deployed server must refuse it with a 401 that points at its OAuth metadata.
    const body = JSON.stringify({ jsonrpc: "2.0", id: 1, method: "initialize", params: {
      protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "setup-verify", version: "0" } } });
    const mcp = await get("/mcp", { method: "POST", body, headers: { "Content-Type": "application/json", Accept: "application/json, text/event-stream" } });
    const www = mcp.headers.get("www-authenticate") || "";
    add("mcp_unauthenticated_401", mcp.status === 401 && www.includes("resource_metadata="),
      "POST /mcp without a token must return 401 with WWW-Authenticate: Bearer resource_metadata=...; redeploy and check src/index.ts wires the OAuth provider",
      { status: mcp.status, has_resource_metadata: www.includes("resource_metadata=") });
    const metaUrl = /resource_metadata="?([^",\s]+)/.exec(www)?.[1] ?? "";
    add("resource_metadata_origin", Boolean(metaUrl) && (metaUrl === url || metaUrl.startsWith(url + "/")),
      metaUrl
        ? `resource_metadata in WWW-Authenticate is ${metaUrl}, not under ${url}. Behind a proxy the server must know its public origin; check the URL you passed is the Worker origin`
        : "The 401 challenge on POST /mcp carries no resource_metadata, so its origin cannot be checked; redeploy and check src/index.ts wires the OAuth provider",
      { resource_metadata: metaUrl });
    for (const [name, path] of [["protected_resource_metadata", "/.well-known/oauth-protected-resource/mcp"],
                                ["authorization_server_metadata", "/.well-known/oauth-authorization-server"]]) {
      const r = await get(path);
      let ok = false;
      try {
        const data = JSON.parse(r.text);
        ok = r.status === 200 && Boolean(data) && typeof data === "object" && !Array.isArray(data);
      } catch {
        ok = false;
      }
      add(name, ok, `GET ${path} must return a JSON document; check the Worker is the deployed version and the URL is the Worker origin`, { status: r.status });
    }
    const root = await get("/");
    add("ui_root_200", root.status === 200, "GET / must return 200 (the account UI); check static assets are bundled and deployed", { status: root.status });
  } catch (e) {
    add("reachable", false, `Could not reach ${url}: ${reason(e)}. Check the URL, DNS, and that the Worker is deployed`);
  }
  return checks;
}
