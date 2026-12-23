import { GraphError } from "./graph";
import { ToolError } from "./tool-common";
import type { ToolCtx } from "./mail-tools";

export function microsoftWorkAccount(token?: string): boolean {
  try {
    const part = token?.split(".")[1];
    if (!part) return false;
    const claims = JSON.parse(atob(part.replace(/-/g, "+").replace(/_/g, "/"))) as { tid?: unknown };
    return typeof claims.tid === "string" && /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(claims.tid) && claims.tid.toLowerCase() !== "9188040d-6c67-4c5b-b112-36a304b66dad";
  } catch { return false; }
}

export async function graphChatRequest(ctx: ToolCtx, method: string, path: string, opts: { query?: Record<string, string | number | undefined>; body?: unknown } = {}) {
  try {
    return await ctx.graph!.request(method, path, { ...opts, noRetry: true });
  } catch (e) {
    if (e instanceof GraphError) throw new ToolError(`Microsoft Teams error ${e.status}${method === "POST" && (e.status >= 500 || e.status < 400) ? "; send outcome is uncertain, check before retrying" : ""}`);
    if (method === "POST") throw new ToolError("Microsoft Teams send outcome is uncertain; check the destination before retrying");
    throw e;
  }
}
