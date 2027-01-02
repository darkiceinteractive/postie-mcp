import type { Run } from "./call-log";
import { ToolError } from "./tool-common";
import type { Env } from "./env";

import { fakeOrigin } from "./demo-origins";

export const PROVIDER_TIMEOUT_MS = 30_000;
// Check the decoded stream, since compressed Content-Length cannot bound memory used by JSON parsers.
export const PROVIDER_MAX_BYTES = 16 * 1024 * 1024;
export class ProviderResponseTooLarge extends ToolError {}

// Errors of requests that got no whole answer. Other calls can wait on the same request, and each of them is then given the same error.
export const lostRequests = new WeakSet<object>();

// Share one decoded-byte ceiling across the short-lived clients in a multi-account read.
// Cached token issuers keep the original environment, so a later call starts with a fresh allowance.
const readBudget = Symbol("providerReadBudget");
export type ProviderBudget = { remaining: number; calls?: number; allowed?: () => boolean };
// Handlers reword provider errors, so what a refusal said is noted here, where every request passes.
const refusalNote = Symbol("providerRefusal");
/**
 * `forbidden`: a request with a token was answered 403. `scope`: the provider said the token lacks a permission.
 * `permitted` throws when the call may no longer go on. Every request asks it, as access can be withdrawn while a token is on its way.
 * It is told whether the request is a change and its address, and may have to read something first. It is then asked again.
 * `changes` counts the changes that went out and were not turned away.
 * `grant` is the token cache the call began with, which tells its account's grant from a later link.
 * `run` counts the requests for the log and notes how the last one failed.
 */
export type Refusal = { forbidden: boolean; scope: boolean; permitted?: (change?: boolean, url?: URL) => Promise<void> | void; changes?: number; grant?: object; run?: Run };
// Told the access token of a request answered 401. Only some callers repeat the request with a new token, so the refusal is reported here for all of them.
const tokenRefused = Symbol("providerTokenRefused");
type FetchEnv = Pick<Env, "DEMO_MODE"> & { [readBudget]?: ProviderBudget; [refusalNote]?: Refusal; [tokenRefused]?: (token: string) => void };
export function budgetedEnv<T extends Pick<Env, "DEMO_MODE">>(env: T, budget?: ProviderBudget, refusal?: Refusal, onTokenRefused?: (token: string) => void): T {
  return { ...env, ...(budget ? { [readBudget]: budget } : {}), ...(refusal ? { [refusalNote]: refusal } : {}), ...(onTokenRefused ? { [tokenRefused]: onTokenRefused } : {}) };
}

// Exact codes only: Google's insufficientFilePermissions, for one, is about a file and not about the token.
const SCOPE_REFUSAL = /"insufficientPermissions"|\bACCESS_TOKEN_SCOPE_INSUFFICIENT\b|insufficient authentication scopes|\bOAUTH_SCOPE_MISMATCH\b|\bINVALID_OAUTHSCOPE\b/;

async function noteRefusal(response: Response, note?: Refusal, refused?: () => void): Promise<Response> {
  if (response.status !== 401 && response.status !== 403) return response;
  if (note && response.status === 403) note.forbidden = true;
  let text = "";
  try {
    text = await response.clone().text();
  } catch {
    // The caller reads the same body and reports the failure.
  }
  if (note && SCOPE_REFUSAL.test(text)) note.scope = true;
  // A new token would lack the same permission, and Zoho issues only 10 in 10 minutes.
  if (response.status === 401 && !/scope/i.test(text)) refused?.();
  return response;
}

// POST requests that only ask, that open an upload, which holds nothing until the bytes are sent, or that hand Zoho an attachment,
// which is in no message until a later request puts it there.
const ASKS = /\/(?:\$batch|batch\/gmail\/v1|freeBusy|createUploadSession|messages\/attachments)$/;
const isChange = (method = "GET", url: URL) => !/^(?:GET|HEAD)$/i.test(method) && !ASKS.test(url.pathname);

/** For a change that a provider turned away with an HTTP status that does not say so. */
export function turnedAway(env: FetchEnv, method: string, url: URL): void {
  const note = env[refusalNote];
  if (note?.changes && isChange(method, url)) note.changes--;
}

// Guard at the request boundary too. Providers may return redirects and pre-authorised URLs.
export function providerFetch(env: FetchEnv, input: string | URL, init: RequestInit = {}): Promise<Response> {
  const url = new URL(input);
  if (env.DEMO_MODE === "1" && (url.origin !== fakeOrigin || url.username || url.password)) throw new Error("Demo requests must use the local fake server");

  const note = env[refusalNote];
  const change = !!note && isChange(init.method, url);
  const wait = note?.permitted?.(change, url);
  if (wait) return wait.then(() => providerFetch(env, input, init));
  if (change) note.changes = (note.changes ?? 0) + 1;
  const onRefused = env[tokenRefused];
  // A pre-authorised address is called without a token, so its 401 or 403 says nothing about one or its permissions.
  const token = (note || onRefused) && new Headers(init.headers).get("authorization")?.replace(/^\S+\s+/, "");
  const response = fetchWithDeadline(url, init, env[readBudget], note?.run);
  return token || change ? response.then((res) => {
    if (change && res.status >= 400 && res.status < 500) note.changes!--;
    return token ? noteRefusal(res, note, () => onRefused?.(token)) : res;
  }) : response;
}

async function fetchWithDeadline(url: URL, init: RequestInit, budget?: ProviderBudget, run?: Run): Promise<Response> {
  if (budget && budget.remaining <= 0) throw new ToolError("Shared response limit reached. Try a smaller search or one account.");
  if (budget?.allowed && !budget.allowed()) throw new ToolError("Access changed during read.");
  if (budget?.calls !== undefined && budget.calls-- <= 0) throw new ToolError("Shared request limit reached.");
  const headers = new Headers(init.headers);
  if ((init.method ?? "GET").toUpperCase() === "GET" && !headers.has("range")) {
    if (!headers.has("accept-encoding")) headers.set("accept-encoding", "gzip");
    if ((url.hostname === "googleapis.com" || url.hostname.endsWith(".googleapis.com")) && !headers.has("user-agent")) headers.set("user-agent", "Postie (gzip)");
  }

  const failed = (error: unknown) => {
    if (error instanceof ToolError) return;
    const timeout = error instanceof DOMException && error.name === "TimeoutError";
    if (!timeout && error instanceof Object) lostRequests.add(error);
    if (run) run.lastFailure = timeout ? "timeout" : "network_error";
  };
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
    if (run) run.calls++;
    const pending = fetch(url, { ...init, headers, signal: controller.signal, redirect: "manual" });
    pending.then((response) => { if (controller.signal.aborted) void response.body?.cancel().catch(() => {}); }, () => {});
    const response = await Promise.race([pending, aborted]);
    if (run) run.lastFailure = response.status >= 400 ? `http_${response.status}` : undefined;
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
          failed(controller.signal.reason);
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
          if (!done) { done = true; cleanup(); failed(error); void reader.cancel(error).catch(() => {}); stream.error(error); }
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
    failed(error);
    throw error;
  }
}

export function validTransferUrl(demo: boolean, url: URL, kind: "upload" | "download") {
  if (url.username || url.password) return false;
  if (!demo) return url.protocol === "https:";
  return url.origin === fakeOrigin && url.pathname.startsWith(kind === "upload" ? "/upload/session/" : "/download/");
}
