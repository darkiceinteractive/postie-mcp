import { env } from "cloudflare:workers";
import { createExecutionContext, waitOnExecutionContext } from "cloudflare:test";
import { McpServer } from "@modelcontextprotocol/server";
import { createMcpHandler } from "agents/mcp/server";
import { beforeAll, expect, it } from "vitest";
import { DISCOVERY } from "../../src/discovery";
import { TOOLS } from "../../src/tools";
import { AREAS } from "../../src/areas";
import { PROVIDERS } from "../../src/providers";
import { installFake } from "../fake-google";
import { ORIGIN, rpc } from "../mcp-client";
import { connect, fresh } from "./connector";

beforeAll(installFake);

it("requires a journey decision for every new provider, area or change to supported tools", () => {
  const matrix = Object.fromEntries(Object.entries(PROVIDERS).map(([name, provider]) => [
    name,
    Object.fromEntries(AREAS.map(area => {
      const tools = area.tools.filter(t => t.noAccount || provider.handlerFor(t));
      return [area.id, tools.length ? new Set(["list_accounts", ...tools.map(t => t.name)]).size : 0];
    })),
  ]));
  expect(matrix).toEqual({
    google: { mail: 23, calendar: 9, files: 11, contacts: 8, tasks: 11, docs: 7, sheets: 7, slides: 7, chat: 7 },
    microsoft: { mail: 22, calendar: 9, files: 11, contacts: 8, tasks: 11, docs: 7, sheets: 7, slides: 7, chat: 7 },
    zoho: { mail: 21, calendar: 9, files: 11, contacts: 7, tasks: 8, docs: 5, sheets: 7, slides: 5, chat: 7 },
  });
});

it("advertises exactly the same schemas and annotations as registering all tools with the SDK", async () => {
  await fresh();
  const token = (await connect("/mcp")).access_token;
  const { body } = await rpc(token, "tools/list", {});
  const reference = createMcpHandler(async () => {
    const server = new McpServer({ name: "reference", version: "1" });
    for (const def of [...TOOLS, ...DISCOVERY]) {
      server.registerTool(def.name, {
        title: def.title, description: def.description, inputSchema: def.input,
        annotations: { readOnlyHint: !!def.readOnly, destructiveHint: !!def.destructive },
      }, async () => { throw new Error("Discovery must not invoke any tool"); });
    }
    return server;
  }, { route: "/mcp" });
  const context = createExecutionContext();
  const res = await reference(new Request(ORIGIN + "/mcp", {
    method: "POST",
    headers: { "content-type": "application/json", accept: "application/json, text/event-stream" },
    body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/list", params: {} }),
  }), env, context);
  const data = (await res.text()).split("\n").find(line => line.startsWith("data:"))!;
  await waitOnExecutionContext(context);
  expect(JSON.parse(data.slice(5)).result.tools).toEqual(body.result.tools);
});
