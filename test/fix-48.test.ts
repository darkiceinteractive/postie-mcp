import { afterEach, describe, expect, it, vi } from "vitest";
import type { Env } from "../src/env";
import { GmailClient, TokenCache } from "../src/gmail";
import { GraphClient } from "../src/graph";

// Answers each request with the next status, recording the token it carried.
function serve(...statuses: number[]) {
  const sent: string[] = [];
  vi.stubGlobal("fetch", async (_url: unknown, init: RequestInit) => {
    sent.push(new Headers(init.headers).get("authorization")!);
    const status = statuses.shift()!;
    return Response.json(status === 200 ? { ok: true } : { error: { message: `status ${status}` } }, { status, headers: status === 429 ? { "retry-after": "0" } : {} });
  });
  let refreshes = 0;
  const tokens = new TokenCache({} as Env, async () => "rt", { issue: async () => ({ access_token: `T${++refreshes}`, expires_in: 3600 }) });
  return { sent, tokens, refreshes: () => refreshes };
}

const graph = (tokens: TokenCache, retry = true) => new GraphClient({ GRAPH_API_BASE: "https://graph.test" } as Env, tokens, {}, retry);
const gmail = (tokens: TokenCache, retry = true) => new GmailClient({ GMAIL_API_BASE: "https://gmail.test" } as Env, tokens, retry);

afterEach(() => vi.unstubAllGlobals());

describe("#48 a 429 never rejects a token", () => {
  it("Graph: 401 then 429 refreshes the token once", async () => {
    const s = serve(401, 429, 200);
    await s.tokens.get();
    await expect(graph(s.tokens).request("GET", "messages")).resolves.toEqual({ ok: true });
    expect(s.sent).toEqual(["Bearer T1", "Bearer T2", "Bearer T2"]);
    expect(s.refreshes()).toBe(2);
  });

  it("Gmail retries a 429 once with the same token", async () => {
    const s = serve(429, 200);
    await expect(gmail(s.tokens).request("GET", "labels")).resolves.toEqual({ ok: true });
    expect(s.sent).toEqual(["Bearer T1", "Bearer T1"]);
  });

  it("Gmail: 401 then 429 refreshes the token once", async () => {
    const s = serve(401, 429, 200);
    await s.tokens.get();
    await expect(gmail(s.tokens).request("GET", "labels")).resolves.toEqual({ ok: true });
    expect(s.sent).toEqual(["Bearer T1", "Bearer T2", "Bearer T2"]);
  });

  it("Gmail gives up after the second 429", async () => {
    const s = serve(429, 429);
    await expect(gmail(s.tokens).request("GET", "labels")).rejects.toMatchObject({ status: 429 });
    expect(s.sent).toHaveLength(2);
  });

  it("Gmail does not retry when the client is budgeted", async () => {
    const s = serve(429);
    await expect(gmail(s.tokens, false).request("GET", "labels")).rejects.toMatchObject({ status: 429 });
    expect(s.sent).toHaveLength(1);
  });
});
