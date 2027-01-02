import { hostHeaderValidationResponse, localhostAllowedHostnames, localhostAllowedOrigins, originValidationResponse } from "@modelcontextprotocol/server";
import { readCapped } from "./events";

// Match the transport's ceiling, including uploads and large multi-account cursors.
export const MCP_BODY_LIMIT = 4 * 1024 * 1024;

type Message = { jsonrpc?: string; id?: string | number; method?: unknown; params?: Record<string, unknown> };

export async function prepareMcp(request: Request): Promise<Response | { request: Request; message: Message }> {
  if (request.method !== "POST") return { request, message: {} };
  const host = new URL(request.url).hostname;
  const local = localhostAllowedHostnames();
  const worker = host.endsWith(".workers.dev");
  if (local.includes(host) || worker) {
    const hostError = hostHeaderValidationResponse(request, worker ? [host] : local);
    if (hostError) return hostError;
  }
  const originError = originValidationResponse(request, [...localhostAllowedOrigins(), ...(worker ? [host] : [])]);
  if (originError) return originError;
  if (request.headers.get("content-type")?.split(";")[0].trim().toLowerCase() !== "application/json") {
    return new Response("Expected application/json", { status: 415 });
  }
  const tooLarge = () => new Response("MCP request too large", { status: 413 });
  if (Number(request.headers.get("content-length")) > MCP_BODY_LIMIT) return tooLarge();
  // Cloning a streamed upload here could buffer an unbounded second copy before the SDK reads it.
  const { text, over } = await readCapped(request.body, MCP_BODY_LIMIT);
  if (over) return tooLarge();
  const header = request.headers.get("mcp-method");
  const name = request.headers.get("mcp-name");
  let message: Message = {};
  try { message = JSON.parse(text) ?? {}; } catch { /* Let the SDK report a parse error. */ }
  if (header && header !== message.method) return new Response("Mcp-Method does not match method", { status: 400 });
  if (message.method === "tools/call" && name && name !== message.params?.name) {
    return new Response("Mcp-Name does not match params.name", { status: 400 });
  }
  const headers = new Headers(request.headers);
  headers.delete("content-length");
  return { request: new Request(request, { headers, body: text }), message };
}

function acceptsGzip(request: Request) {
  const offered = request.cf?.clientAcceptEncoding ?? request.headers.get("accept-encoding");
  if (typeof offered !== "string") return false;
  let wildcard = 0;
  let gzip: number | undefined;
  let identity = 0;
  for (const part of offered.toLowerCase().split(",")) {
    const [encoding, ...params] = part.trim().split(/\s*;\s*/);
    const q = params.find((p) => /^q\s*=/.test(p));
    const raw = q ? Number(q.slice(q.indexOf("=") + 1)) : 1;
    const weight = raw > 0 && raw <= 1 ? raw : 0;
    if (encoding === "gzip") gzip = weight;
    if (encoding === "identity") identity = weight;
    if (encoding === "*") wildcard = weight;
  }
  const supported = gzip ?? wildcard;
  return supported > 0 && supported >= identity;
}

// Discovery returns one finite catalog, even when the legacy transport wraps it in an SSE event.
// Never introduce compression buffering into live tool progress or event delivery.
export function mcpResponse(request: Request, response: Response, discovery: boolean): Response {
  const headers = new Headers(response.headers);
  const noTransform = discovery || headers.get("cache-control")?.includes("no-transform");
  headers.set("cache-control", noTransform ? "private, no-store, no-transform" : "private, no-store");
  if (discovery && response.status === 200 && response.body && !headers.has("content-encoding")) {
    headers.append("vary", "Accept-Encoding");
    if (acceptsGzip(request)) {
      headers.set("content-encoding", "gzip");
      headers.delete("content-length");
      return new Response(response.body.pipeThrough(new CompressionStream("gzip")), {
        status: response.status, statusText: response.statusText, headers, encodeBody: "manual",
      });
    }
  }
  return new Response(response.body, { status: response.status, statusText: response.statusText, headers });
}
