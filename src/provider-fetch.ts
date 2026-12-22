import { ToolError } from "./tool-common";
import type { Env } from "./env";

import { fakeOrigin } from "./demo-origins";

export const PROVIDER_TIMEOUT_MS = 30_000;
// Check the decoded stream, since compressed Content-Length cannot bound memory used by JSON parsers.
export const PROVIDER_MAX_BYTES = 16 * 1024 * 1024;
export class ProviderResponseTooLarge extends ToolError {}

// Share one decoded-byte ceiling across the short-lived clients in a multi-account read.
// Cached token issuers keep the original environment, so a later call starts with a fresh allowance.
const readBudget = Symbol("providerReadBudget");
export type ProviderBudget = { remaining: number; calls?: number; allowed?: () => boolean };
// Handlers reword provider errors, so what a refusal said is noted here, where every request passes.
const refusalNote = Symbol("providerRefusal");
/** `forbidden`: a request was answered 403. `scope`: the provider said the token lacks a permission. */
export type Refusal = { forbidden: boolean; scope: boolean };
type FetchEnv = Pick<Env, "DEMO_MODE"> & { [readBudget]?: ProviderBudget; [refusalNote]?: Refusal };
export function budgetedEnv<T extends Pick<Env, "DEMO_MODE">>(env: T, budget?: ProviderBudget, refusal?: Refusal): T {
  return budget || refusal ? { ...env, ...(budget ? { [readBudget]: budget } : {}), ...(refusal ? { [refusalNote]: refusal } : {}) } : env;
}

// Exact codes only: Google's insufficientFilePermissions, for one, is about a file and not about the token.
const SCOPE_REFUSAL = /"insufficientPermissions"|\bACCESS_TOKEN_SCOPE_INSUFFICIENT\b|insufficient authentication scopes|\bOAUTH_SCOPE_MISMATCH\b|\bINVALID_OAUTHSCOPE\b/;

async function noteRefusal(response: Response, note: Refusal): Promise<Response> {
  if (response.status !== 401 && response.status !== 403) return response;
  if (response.status === 403) note.forbidden = true;
  try {
    if (SCOPE_REFUSAL.test(await response.clone().text())) note.scope = true;
  } catch {
    // The caller reads the same body and reports the failure.
  }
  return response;
}

// Guard at the request boundary too. Providers may return redirects and pre-authorised URLs.
export function providerFetch(env: FetchEnv, input: string | URL, init: RequestInit = {}): Promise<Response> {
  const url = new URL(input);
  if (env.DEMO_MODE === "1" && (url.origin !== fakeOrigin || url.username || url.password)) throw new Error("Demo requests must use the local fake server");

  const note = env[refusalNote];
  const response = fetchWithDeadline(url, init, env[readBudget]);
  return note ? response.then((res) => noteRefusal(res, note)) : response;
}

async function fetchWithDeadline(url: URL, init: RequestInit, budget?: ProviderBudget): Promise<Response> {
  if (budget && budget.remaining <= 0) throw new ToolError("Shared response limit reached. Try a smaller search or one account.");
  if (budget?.allowed && !budget.allowed()) throw new ToolError("Access changed during read.");
  if (budget?.calls !== undefined && budget.calls-- <= 0) throw new ToolError("Shared request limit reached.");
  const headers = new Headers(init.headers);
  if ((init.method ?? "GET").toUpperCase() === "GET" && !headers.has("range")) {
    if (!headers.has("accept-encoding")) headers.set("accept-encoding", "gzip");
    if ((url.hostname === "googleapis.com" || url.hostname.endsWith(".googleapis.com")) && !headers.has("user-agent")) headers.set("user-agent", "Postie (gzip)");
  }

  const controller = new AbortController();
  const caller = init.signal;
  const abort = () => controller.abort(caller?.reason);
  if (caller?.aborted) throw caller.reason;
  else caller?.addEventListener("abort", abort, { once: true });
  const timer = setTimeout(() => controller.abort(new DOMException("Provider request timed out", "TimeoutError")), PROVIDER_TIMEOUT_MS);
  const cleanup = () => { clearTimeout(timer); caller?.removeEventListener("abort", abort); };
  const aborted = new Promise<never>((_, reject) => {
    if (controller.signal.aborted) reject(controller.signal.reason);
    else controller.signal.addEventListener("abort", () => reject(controller.signal.reason), { once: true });
  });

  try {
    const pending = fetch(url, { ...init, headers, signal: controller.signal, redirect: "manual" });
    pending.then((response) => { if (controller.signal.aborted) void response.body?.cancel().catch(() => {}); }, () => {});
    const response = await Promise.race([pending, aborted]);
    if (!response.body) { cleanup(); return response; }
    const reader = response.body.getReader();
    let done = false;
    let received = 0;
    const body = new ReadableStream<Uint8Array>({
      start(stream) {
        controller.signal.addEventListener("abort", () => {
          if (done) return;
          done = true;
          cleanup();
          void reader.cancel(controller.signal.reason).catch(() => {});
          stream.error(controller.signal.reason);
        }, { once: true });
      },
      async pull(stream) {
        if (done) return;
        try {
          const part = await reader.read();
          if (done) return;
          if (part.done) { done = true; cleanup(); stream.close(); }
          else {
            received += part.value.byteLength;
            if (received > PROVIDER_MAX_BYTES) throw new ProviderResponseTooLarge("Provider response exceeds the 16 MiB limit. Request less data or check the outcome of any change before retrying.");
            if (budget && (budget.remaining -= part.value.byteLength) < 0) {
              throw new ToolError("Shared response limit reached. Try a smaller search or one account.");
            }
            stream.enqueue(part.value);
          }
        } catch (error) {
          if (!done) { done = true; cleanup(); void reader.cancel(error).catch(() => {}); stream.error(error); }
        }
      },
      cancel(reason) { done = true; cleanup(); return reader.cancel(reason); },
    });
    const wrapped = new Response(body, { status: response.status, statusText: response.statusText, headers: response.headers });
    Object.defineProperties(wrapped, {
      url: { value: response.url }, redirected: { value: response.redirected }, type: { value: response.type },
    });
    return wrapped;
  } catch (error) {
    cleanup();
    throw error;
  }
}

export function validTransferUrl(demo: boolean, url: URL, kind: "upload" | "download") {
  if (url.username || url.password) return false;
  if (!demo) return url.protocol === "https:";
  return url.origin === fakeOrigin && url.pathname.startsWith(kind === "upload" ? "/upload/session/" : "/download/");
}
