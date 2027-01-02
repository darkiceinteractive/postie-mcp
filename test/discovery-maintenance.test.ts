import { createExecutionContext, waitOnExecutionContext } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { McpServer } from "@modelcontextprotocol/server";
import { createMcpHandler } from "agents/mcp/server";
import { expect, it } from "vitest";
import { mcpResponse, prepareMcp } from "../src/mcp-transport";
import { TOOLS, describeOnce } from "../src/tools";

it("reuses only tool descriptions and preserves every SDK schema, title and annotation", async () => {
  const reference = createMcpHandler(async () => {
    const server = new McpServer({ name: "reference", version: "1" });
    for (const def of TOOLS) {
      server.registerTool(def.name, {
        title: def.title, description: def.description, inputSchema: def.input,
        annotations: { readOnlyHint: !!def.readOnly, destructiveHint: !!def.destructive },
      }, async () => { throw new Error("Discovery must not invoke a tool"); });
    }
    return server;
  }, { route: "/mcp" });
  const context = createExecutionContext();
  const response = await reference(new Request("https://example.test/mcp", {
    method: "POST",
    headers: { "content-type": "application/json", accept: "application/json, text/event-stream" },
    body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/list", params: {} }),
  }), env, context);
  const data = (await response.text()).split("\n").find(line => line.startsWith("data:"))!;
  await waitOnExecutionContext(context);
  expect(TOOLS.map(describeOnce)).toEqual(JSON.parse(data.slice(5)).result.tools);
  for (const tool of TOOLS) expect(describeOnce(tool)).toBe(describeOnce(tool));
});

it("honours encoding preferences, keeps other Vary entries and never double compresses", async () => {
  const content = "catalogue ".repeat(1000);
  for (const [encoding, compress] of [
    ["br, GZip; q=0.7", true], ["*", true], ["gzip;q=0,*", false],
    ["gzip;q=0.2, identity;q=1", false], ["identity;q=0.1, gzip;q=0.8", true],
    ["identity", false], ["", false], ["gzip;q=invalid", false],
  ] as const) {
    const req = new Request("https://example.test/mcp", { headers: { "accept-encoding": encoding } });
    const source = new Response(content, { headers: { vary: "Origin", "content-length": String(content.length) } });
    const response = mcpResponse(req, source, true);
    expect(response.headers.get("vary")).toContain("Origin");
    expect(response.headers.get("content-encoding")).toBe(compress ? "gzip" : null);
    if (compress) expect(response.headers.has("content-length")).toBe(false);
    const stream = compress ? response.body!.pipeThrough(new DecompressionStream("gzip")) : response.body;
    expect(await new Response(stream).text()).toBe(content);
  }
  const request = new Request("https://example.test/mcp", { headers: { "accept-encoding": "gzip" } });
  for (const [res, status, encoding, body] of [
    [new Response(null, { status: 204 }), 204, null, ""],
    [new Response("missing", { status: 404 }), 404, null, "missing"],
    [new Response("encoded", { headers: { "content-encoding": "br" } }), 200, "br", "encoded"],
  ] as const) {
    const response = mcpResponse(request, res, true);
    expect(response.status).toBe(status);
    expect(response.headers.get("content-encoding")).toBe(encoding);
    expect(await response.text()).toBe(body);
  }
});

const post = (body: BodyInit | null) => new Request("https://example.test/mcp", {
  method: "POST", headers: { "content-type": "application/json" }, body,
});

it("leaves malformed and missing bodies for the SDK to handle", async () => {
  for (const body of [null, "{"]) {
    const prepared = await prepareMcp(post(body));
    expect(prepared).not.toBeInstanceOf(Response);
    const { request, message } = prepared as Exclude<typeof prepared, Response>;
    expect(message).toEqual({});
    expect(await request.text()).toBe(body ?? "");
  }
});

it("reads streamed input split inside a character and leaves it intact for the SDK", async () => {
  const payload = JSON.stringify({ method: "tools/list", id: "é" });
  const encoder = new TextEncoder();
  for (const length of [65_536, 65_537]) {
    const bytes = encoder.encode(payload.padEnd(length - 1));
    const split = bytes.indexOf(0xc3) + 1;
    const body = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(bytes.slice(0, split));
        controller.enqueue(bytes.slice(split, length - 1));
        controller.enqueue(bytes.slice(-1));
        controller.close();
      },
    });
    const request = post(body);
    expect(request.headers.has("content-length")).toBe(false);
    const prepared = await prepareMcp(request);
    expect(prepared).not.toBeInstanceOf(Response);
    const ready = prepared as Exclude<typeof prepared, Response>;
    expect(ready.message).toEqual(JSON.parse(payload));
    expect(await ready.request.json()).toEqual(JSON.parse(payload));
  }
});
