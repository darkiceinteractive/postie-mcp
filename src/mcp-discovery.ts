import { z } from "zod";
import type { ToolDef } from "./tools";

function describe(tool: ToolDef) {
  const schema = z.toJSONSchema(tool.input, { io: "input", target: "draft-2020-12" });
  if (schema.type !== "object") throw new Error("Expected object input for " + tool.name);
  const inputSchema: { type: "object"; [key: string]: unknown } = { ...schema, type: "object" };
  return {
    name: tool.name,
    title: tool.title,
    description: tool.description,
    inputSchema,
    annotations: { readOnlyHint: !!tool.readOnly, destructiveHint: !!tool.destructive },
  };
}

// Only static definitions are shared. The Hub supplies the permitted names for every request.
const descriptions = new WeakMap<ToolDef, ReturnType<typeof describe>>();
export function describeOnce(tool: ToolDef) {
  let description = descriptions.get(tool);
  if (!description) {
    description = describe(tool);
    descriptions.set(tool, description);
  }
  return description;
}

function acceptsGzip(request: Request) {
  const offered = request.cf?.clientAcceptEncoding ?? request.headers.get("accept-encoding");
  if (typeof offered !== "string") return false;
  let wildcard = 0;
  let gzip: number | undefined;
  let identity = 0;
  for (const part of offered.toLowerCase().split(",")) {
    const [encoding, ...params] = part.trim().split(/\s*;\s*/);
    const q = params.find(p => /^q\s*=/.test(p));
    const raw = q ? Number(q.slice(q.indexOf("=") + 1)) : 1;
    const weight = raw > 0 && raw <= 1 ? raw : 0;
    if (encoding === "gzip") gzip = weight;
    if (encoding === "identity") identity = weight;
    if (encoding === "*") wildcard = weight;
  }
  const supported = gzip ?? wildcard;
  return supported > 0 && supported >= identity;
}

// Only the finite catalogue is compressed, never a live tool or event stream.
export function discoveryResponse(request: Request, response: Response) {
  if (response.status !== 200 || !response.body || response.headers.has("content-encoding")) return response;
  const headers = new Headers(response.headers);
  headers.set("cache-control", "private, no-store, no-transform");
  headers.append("vary", "Accept-Encoding");
  if (!acceptsGzip(request)) return new Response(response.body, { headers, statusText: response.statusText });
  headers.set("content-encoding", "gzip");
  headers.delete("content-length");
  return new Response(response.body.pipeThrough(new CompressionStream("gzip")), {
    headers, statusText: response.statusText, encodeBody: "manual",
  });
}
