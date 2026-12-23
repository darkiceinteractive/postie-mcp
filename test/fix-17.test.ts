import { afterEach, describe, expect, it, vi } from "vitest";
import type { Env } from "../src/env";
import { GmailClient, type TokenCache } from "../src/gmail";
import { MAX_ATTACHMENT_BYTES, TOOL_BY_NAME, type ToolCtx } from "../src/tools";

const tokens = { get: async () => ({ token: "fake", gen: 1, scope: "" }) } as unknown as TokenCache;
const big = MAX_ATTACHMENT_BYTES + 1;
const part = (attachmentId: string, size: number) => ({ filename: `${attachmentId}.bin`, mimeType: "application/octet-stream", body: { attachmentId, size } });

// Serves one message whose attachment parts have the given sizes, and `attachment` from the attachment endpoint.
async function fetchAttachment(sizes: Record<string, number>, attachment: object, id = "att1") {
  const urls: string[] = [];
  vi.stubGlobal("fetch", async (input: URL | string) => {
    urls.push(String(input));
    if (String(input).includes("/attachments/")) return Response.json(attachment);
    return Response.json({ id: "m1", payload: { parts: [{ mimeType: "multipart/mixed", parts: Object.entries(sizes).map(([k, v]) => part(k, v)) }] } });
  });
  const row = TOOL_BY_NAME.get("get_attachment")!;
  const ctx = { alias: "a", provider: "google", gmail: new GmailClient({ GMAIL_API_BASE: "https://gmail.test" } as Env, tokens) } as unknown as ToolCtx;
  const result = row.handler(ctx, row.input.parse({ account: "a", message_id: "m1", attachment_id: id }));
  await result.catch(() => {});
  return { result, downloads: urls.filter((u) => u.includes("/attachments/")).length };
}

afterEach(() => vi.unstubAllGlobals());

describe("#17 Gmail get_attachment checks the size before downloading", () => {
  it("refuses an oversized attachment without calling the attachment endpoint", async () => {
    const r = await fetchAttachment({ att1: big }, { size: big, data: "" });
    await expect(r.result).rejects.toThrow(/byte limit/);
    expect(r.downloads).toBe(0);
  });

  it("refuses without downloading when the id is not listed and every attachment is oversized", async () => {
    const r = await fetchAttachment({ att1: big, att2: big }, { size: big, data: "" }, "reissued");
    await expect(r.result).rejects.toThrow(/byte limit/);
    expect(r.downloads).toBe(0);
  });

  it("stops reading a response that is far larger than the limit allows", async () => {
    const r = await fetchAttachment({ att1: 5, att2: big }, { size: 5, data: "a".repeat(2 * MAX_ATTACHMENT_BYTES) }, "reissued");
    await expect(r.result).rejects.toThrow(/byte limit/);
    expect(r.downloads).toBe(1);
  });

  it("downloads an attachment within the limit", async () => {
    const r = await fetchAttachment({ att1: 5, att2: big }, { size: 5, data: btoa("hello") });
    await expect(r.result).resolves.toMatchObject({ size: 5, encoding: "base64" });
    expect(r.downloads).toBe(1);
  });
});
