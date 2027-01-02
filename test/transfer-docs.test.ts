import { afterEach, describe, expect, it, vi } from "vitest";
import { GraphClient } from "../src/graph";
import { TOOL_BY_NAME } from "../src/tools";
import type { ToolCtx } from "../src/tools";

type Provider = "google" | "microsoft" | "zoho";
const start = "<<<UNTRUSTED_DOCUMENT_CONTENT>>>\n", end = "\n<<<END_UNTRUSTED_DOCUMENT_CONTENT>>>";
function transferable(result: any) {
  if (result.truncated || typeof result.text !== "string" || !result.text.startsWith(start) || !result.text.endsWith(end)) throw new Error("Source text is incomplete or invalid.");
  const text = result.text.slice(start.length, -end.length);
  // The read wrapper escapes adjacent angle brackets, so its output may not be reversible.
  if (text.includes("< ") || text.length > 100_000) throw new Error("Source text cannot be copied losslessly.");
  return text;
}

function fakeProviders() {
  const google = new Map<string, string>(), microsoft = new Map<string, Uint8Array>(), zoho = new Map<string, { title: string; text: string }>();
  const calls: string[] = []; let sequence = 0;
  const ctx = {
    google: { alias: "google", provider: "google", callBudget: 36, gmail: { googleApiFetch: async (_service: string, path: string, init: RequestInit) => {
      calls.push(`${init.method} ${path}`);
      if (path === "/v1/documents") { const id = `g${++sequence}`; google.set(id, "\n"); return Response.json({ documentId: id }); }
      const match = /^\/v1\/documents\/(g\d+)(:batchUpdate|\?includeTabsContent=true)$/.exec(path);
      if (!match || !google.has(match[1])) throw new Error("Unexpected Google request");
      if (match[2] === ":batchUpdate") { const body = JSON.parse(String(init.body)); google.set(match[1], body.requests[0].insertText.text + "\n"); return Response.json({}); }
      return Response.json({ documentId: match[1], tabs: [{ tabProperties: { tabId: "tab" }, documentTab: { body: { content: [{ paragraph: { elements: [{ textRun: { content: google.get(match[1]) } }] } }] } } }] });
    } } },
    microsoft: { alias: "microsoft", provider: "microsoft", callBudget: 36, graph: {
      demoMode: false, env: {}, transfer: GraphClient.prototype.transfer,
      sheetsFetch: async (path: string, init: RequestInit) => { calls.push(`${init.method} ${path}`); expect(JSON.parse(String(init.body)).item["@microsoft.graph.conflictBehavior"]).toBe("fail"); return Response.json({ uploadUrl: "https://upload.test/session" }); },
      graphFetch: async (path: string) => { calls.push(`GET ${path}`); const id = /drive\/items\/(m\d+)/.exec(path)?.[1]; if (!id || !microsoft.has(id)) throw new Error("Unexpected Graph request"); return Response.json({ id, name: `${id}.docx`, eTag: "rev", file: { mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } }); },
      download: async (path: string) => { calls.push(`GET ${path}`); const id = /drive\/items\/(m\d+)/.exec(path)?.[1], data = microsoft.get(id ?? ""); if (!data) throw new Error("Missing file"); return { base64: btoa(Array.from(data, n => String.fromCharCode(n)).join("")), truncated: false }; },
    } },
    zoho: { alias: "zoho", provider: "zoho", callBudget: 36, zoho: { request: async (_service: string, method: string, path: string, options?: any) => {
      calls.push(`${method} ${path}`);
      if (method === "POST" && path === "/documents") { const id = `z${++sequence}`, form = options.multipart as FormData; zoho.set(id, { title: String(form.get("filename")), text: String(form.get("text") ?? "") }); return { document_id: id, type: "document" }; }
      const match = /^\/(documents|download)\/(z\d+)$/.exec(path), file = zoho.get(match?.[2] ?? "");
      if (!match || !file) throw new Error("Unexpected Writer request");
      return match[1] === "documents" ? { document_id: match[2], document_name: file.title, type: "document" } : { bytes: new TextEncoder().encode(file.text), type: "text/plain" };
    } } },
  } as unknown as Record<Provider, ToolCtx>;
  vi.stubGlobal("fetch", vi.fn(async (_url: URL, init: RequestInit) => {
    calls.push("PUT upload"); const id = `m${++sequence}`; microsoft.set(id, new Uint8Array(init.body as Uint8Array)); return Response.json({ id, name: `${id}.docx`, eTag: "rev" }, { status: 201 });
  }));
  return { ctx, calls, google, microsoft, zoho };
}

async function invoke(provider: Provider, ctx: ToolCtx, name: string, args: Record<string, unknown>): Promise<any> {
  const tool = TOOL_BY_NAME.get(name)!;
  const input = tool.input.parse({ account: provider, ...args });
  const handler = provider === "google" ? tool.handler : provider === "microsoft" ? tool.outlook : tool.zoho;
  if (!handler) throw new Error("Provider handler unavailable");
  return handler(ctx, input);
}
async function copyDocument(source: Provider, destination: Provider, ctx: Record<Provider, ToolCtx>, id: string) {
  const read = await invoke(source, ctx[source], "read_document", { document_id: id });
  const text = transferable(read);
  return invoke(destination, ctx[destination], "create_document", { title: "Copy", text });
}

afterEach(() => vi.unstubAllGlobals());

describe("document text transfer", () => {
  const pairs: [Provider, Provider][] = [["google", "microsoft"], ["google", "zoho"], ["microsoft", "google"], ["microsoft", "zoho"], ["zoho", "google"], ["zoho", "microsoft"]];
  it.each(pairs)("copies %s to a new %s document and reads it back", async (source, destination) => {
    const fake = fakeProviders(), text = "First line & details\nSecond line\n";
    const original = await invoke(source, fake.ctx[source], "create_document", { title: "Original", text });
    const copy = await copyDocument(source, destination, fake.ctx, original.document_id);
    const read = await invoke(destination, fake.ctx[destination], "read_document", { document_id: copy.document_id });
    expect(transferable(read)).toBe(text);
    expect(copy.created).toBe(1);
    expect(copy.document_id).not.toBe(original.document_id);
    expect(fake.calls.some(call => /DELETE|send|replaceAll/i.test(call))).toBe(false);
    const reread = await invoke(source, fake.ctx[source], "read_document", { document_id: original.document_id });
    expect(transferable(reread)).toBe(text);
  });
  it.each(["google", "microsoft"] as const)("previews the structural final newline and normalizes CRLF for %s", async destination => {
    const fake = fakeProviders();
    for (const input of ["first\r\nlast", "first\nlast\n", "first\nlast\n\n", "\n"]) {
      const original = await invoke("zoho", fake.ctx.zoho, "create_document", { title: "Original", text: input });
      const copy = await copyDocument("zoho", destination, fake.ctx, original.document_id);
      const observed = await invoke(destination, fake.ctx[destination], "read_document", { document_id: copy.document_id });
      const expected = input.replace(/\r\n/g, "\n") + (input.endsWith("\n") ? "" : "\n");
      expect(transferable(observed)).toBe(expected);
    }
  });
  it("refuses truncated, unwrapped, oversized and non-reversible source text", () => {
    expect(() => transferable({ text: `${start}x${end}`, truncated: "limit" })).toThrow();
    expect(() => transferable({ text: "x" })).toThrow();
    expect(() => transferable({ text: `${start}${"x".repeat(100_001)}${end}` })).toThrow();
    expect(() => transferable({ text: `${start}< < ${end}` })).toThrow();
  });
});
