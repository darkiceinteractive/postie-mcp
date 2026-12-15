import { providerFetch } from "./provider-fetch";
import type { Env } from "./env";
import { type TokenCache } from "./gmail";
import { ToolError } from "./tool-common";
import { readCapped } from "./events";

export function googleChatRequest(env: Env, tokens: TokenCache) {
  const base = (env.CHAT_API_BASE || "https://chat.googleapis.com").replace(/\/$/, "");
  return async (method: string, path: string, opts: { query?: Record<string, string | number | undefined>; body?: unknown } = {}) => {
    const url = new URL(`${base}/v1/${path}`);
    for (const [key, value] of Object.entries(opts.query ?? {})) if (value !== undefined) url.searchParams.set(key, String(value));
    const access = await tokens.get();
    let response: Response;
    try {
      response = await providerFetch(env, url, { method, redirect: "manual", headers: { authorization: `Bearer ${access.token}`, ...(opts.body !== undefined ? { "content-type": "application/json" } : {}) }, ...(opts.body !== undefined ? { body: JSON.stringify(opts.body) } : {}) });
    } catch {
      throw new ToolError(method === "POST" ? "Google Chat send outcome is uncertain; check the destination before retrying" : "Google Chat could not be reached");
    }
    if (!response.ok) { await response.body?.cancel(); throw new ToolError(`Google Chat error ${response.status}${method === "POST" && (response.status >= 500 || response.status < 400) ? "; send outcome is uncertain, check before retrying" : ""}`); }
    if (response.status === 204) return {};
    const data = await readCapped(response.body, 1_000_000);
    if (data.over) throw new ToolError(method === "POST" ? "Google Chat response too large; send outcome is uncertain, check before retrying" : "Google Chat response too large");
    try { return JSON.parse(data.text); } catch { throw new ToolError(method === "POST" ? "Google Chat returned an invalid response; send outcome is uncertain, check before retrying" : "Google Chat returned an invalid response"); }
  };
}
