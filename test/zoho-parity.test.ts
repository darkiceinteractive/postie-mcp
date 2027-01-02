import { afterEach, describe, expect, it, vi } from "vitest";
import type { Env } from "../src/env";
import type { TokenCache } from "../src/gmail";
import { ZohoClient, type ZohoService } from "../src/zoho-client";
import { hasZohoScope } from "../src/zoho";
import { scopes } from "../src/zoho-writer";

function setup(response: () => Response) {
  const fetch = vi.fn(async (_url: URL, _opts: RequestInit) => response());
  vi.stubGlobal("fetch", fetch);
  const tokens = { get: async () => ({ token: "fake", gen: 1, scope: "" }) } as unknown as TokenCache;
  const client = new ZohoClient({} as Env, tokens, {
    dc: "au", accountId: "1", folders: { inbox: "1", drafts: "2", sent: "3", spam: "4", trash: "5" },
  });
  return { fetch, client };
}

afterEach(() => vi.unstubAllGlobals());

describe("Zoho parity transport", () => {
  it.each([
    ["contacts", { errors: [{ code: "JSON_PARSE_ERROR", params: "private field" }] }],
    ["mail", { status: { code: 400 }, data: { id: "1" } }],
    ["contacts", { status_code: 500 }],
    ["show", { status: "failure" }],
    ["sheet", { error_code: 100, message: "private field" }],
  ] as [ZohoService, object][])("refuses error bodies even under HTTP 200 on %s", async (service, body) => {
    const { fetch, client } = setup(() => Response.json(body));
    await expect(client.request(service, "POST", "/resource", { once: true })).rejects.toThrow(/^Zoho did not confirm the change\. Check the result before trying again\.$/);
    expect(fetch).toHaveBeenCalledTimes(1);
  });

  it.each([401, 429, 503])("does not repeat writes after status %d", async status => {
    const { fetch, client } = setup(() => new Response("provider error", { status }));
    await expect(client.request("cliq", "POST", "/chats/1/message", { once: true })).rejects.toThrow();
    expect(fetch).toHaveBeenCalledTimes(1);
  });

  it("bounds decoded downloads even without a length and rejects error envelopes", async () => {
    const bytes = setup(() => new Response(new Uint8Array(101)));
    await expect(bytes.client.request("workdrive-download", "GET", "/doc", { binary: true, maxBytes: 100 })).rejects.toThrow("100 byte limit");
    const failure = setup(() => Response.json({ errors: [{ code: 400 }] }));
    await expect(failure.client.request("writer", "GET", "/download/doc", { binary: true })).rejects.toThrow("download error");
  });

  it("does not treat Writer's required WorkDrive permission as a separate Files choice", () => {
    expect(hasZohoScope(scopes, "WorkDrive.files.ALL")).toBe(true);
    for (const operation of ["READ", "CREATE", "UPDATE"]) {
      const scope = "WorkDrive.files." + operation;
      expect(hasZohoScope(scopes, scope)).toBe(false);
      expect(hasZohoScope([...scopes, scope], scope)).toBe(true);
    }
  });
});
