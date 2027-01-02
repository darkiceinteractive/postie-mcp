import { beforeAll, beforeEach, expect, it } from "vitest";
import { fake, installFake } from "../fake-google";
import { connect, fresh, link } from "./connector";
import { send } from "../mcp-client";

beforeAll(installFake);
beforeEach(fresh);
const path = "/mcp/mail";

async function read(token: string, progressToken?: string | number) {
  return send(path, {
    method: "POST",
    headers: { authorization: "Bearer " + token, accept: "application/json, text/event-stream", "content-type": "application/json", "accept-encoding": "gzip" },
    body: JSON.stringify({ jsonrpc: "2.0", id: 17, method: "tools/call", params: {
      name: "list_labels", arguments: { account: "google" }, ...(progressToken === undefined ? {} : { _meta: { progressToken } }),
    } }),
  });
}

function frames(text: string) {
  return text.split(/\r?\n/).filter(l => l.startsWith("data:")).map(l => JSON.parse(l.slice(5)));
}

it("streams progress before a delayed provider read finishes, then one final result", async () => {
  await link("mail", "google");
  const token = (await connect(path)).access_token;
  const fetchFixture = globalThis.fetch;
  let release!: () => void;
  const hold = new Promise<void>(resolve => { release = resolve; });
  let finished = false;
  globalThis.fetch = async (input, init) => {
    const req = new Request(input, init);
    if (new URL(req.url).pathname.endsWith("/labels")) {
      await hold;
      finished = true;
    }
    return fetchFixture(req);
  };
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    timer = setTimeout(release, 2000);
    const res = await read(token, 0);
    expect(res.headers.get("content-type")).toContain("text/event-stream");
    expect(res.headers.get("content-encoding")).toBeNull();
    const reader = res.body!.getReader();
    const utf = new TextDecoder();
    let text = "";
    while (!/\r?\n\r?\n/.test(text) || !text.includes("data:")) {
      const { done, value } = await reader.read();
      if (done) break;
      text += utf.decode(value, { stream: true });
    }
    expect(finished).toBe(false);
    expect(frames(text)[0]).toMatchObject({ method: "notifications/progress", params: { progressToken: 0, progress: 0 } });
    release();
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      text += utf.decode(value, { stream: true });
    }
    const events = frames(text + utf.decode());
    expect(finished).toBe(true);
    expect(events.filter(event => event.id === 17)).toHaveLength(1);
    expect(events.at(-1)).toMatchObject({ id: 17, result: { isError: false } });
    expect(JSON.parse(events.at(-1).result.content[0].text).account).toBe("google");
    expect(fake.calls.filter(c => c.path.startsWith("labels"))).toHaveLength(1);
  } finally {
    clearTimeout(timer);
    release();
    globalThis.fetch = fetchFixture;
  }
});

it("keeps ordinary reads to one result when progress was not requested", async () => {
  await link("mail", "google");
  const token = (await connect(path)).access_token;
  const events = frames(await (await read(token)).text());
  expect(events).toHaveLength(1);
  expect(events[0]).toMatchObject({ id: 17, result: { isError: false } });
});

it("returns a single JSON result to a modern client even with a progress token", async () => {
  await link("mail", "google");
  const token = (await connect(path)).access_token;
  const protocol = "2026-07-28";
  const res = await send(path, {
    method: "POST",
    headers: {
      authorization: "Bearer " + token, accept: "application/json, text/event-stream", "content-type": "application/json",
      "mcp-method": "tools/call", "mcp-name": "list_labels", "mcp-protocol-version": protocol,
    },
    body: JSON.stringify({ jsonrpc: "2.0", id: 18, method: "tools/call", params: {
      name: "list_labels", arguments: { account: "google" }, _meta: {
        progressToken: "read", "io.modelcontextprotocol/protocolVersion": protocol,
        "io.modelcontextprotocol/clientInfo": { name: "test", version: "1" }, "io.modelcontextprotocol/clientCapabilities": {},
      },
    } }),
  });
  expect(res.headers.get("content-type")).toContain("application/json");
  expect(await res.json()).toMatchObject({ id: 18, result: { isError: false } });
  expect(fake.calls.filter(c => c.path.startsWith("labels"))).toHaveLength(1);
});
