// What the server writes to its log: one line for each tool call, and the class of an error everywhere else.
// Never log an address, an argument or an error's message. A provider's message can quote the mail it is about, and Cloudflare keeps the lines for days.
import { DISCOVERY } from "./discovery";
import { EventError } from "./events";
import { GmailError, ReauthRequired, UnreadableToken } from "./gmail";
import { GoogleAuthError } from "./google";
import { GoogleApiError } from "./google-api";
import { GraphError } from "./graph";
import { MicrosoftAuthError } from "./microsoft";
import { MimeError } from "./mime";
import { lostRequests } from "./provider-fetch";
import { TOOL_BY_NAME, ToolError, type Provider } from "./tools";
import { ZohoAuthError } from "./zoho";
import { ZohoError } from "./zoho-client";

/** One account's part of a tool call. provider-fetch.ts fills in `calls` and `lastFailure`, which is how the last request failed if it did. */
export interface Run {
  provider: Provider;
  calls: number;
  lastFailure?: string;
  // Set when this part failed.
  error?: string;
}

/** What is noted while a tool call runs. `error` is for a failure that belongs to no account. */
export interface ToolCall {
  runs: Run[];
  error?: string;
}

export function startRun(call: ToolCall, provider: Provider): Run {
  const run: Run = { provider, calls: 0 };
  call.runs.push(run);
  return run;
}

/** A short fixed word for an error, safe to log. It never holds any of the error's own text. */
export function errorClass(e: unknown): string {
  if (e instanceof DOMException && e.name === "TimeoutError") return "timeout";
  if (e instanceof Object && lostRequests.has(e)) return "network_error";
  if (e instanceof ReauthRequired) return "reauth_needed";
  if (e instanceof UnreadableToken) return "unreadable";
  if (e instanceof GoogleAuthError || e instanceof MicrosoftAuthError || e instanceof ZohoAuthError) return e.code === "invalid_client" ? "invalid_client" : "token_error";
  // ZohoError has status 0 when Postie stopped the request itself, and a 2xx one when the answer made no sense.
  if (e instanceof GmailError || e instanceof GoogleApiError || e instanceof GraphError || e instanceof ZohoError) return e.status >= 400 ? `http_${e.status}` : e.status ? "bad_response" : "refused";
  if (e instanceof ToolError && e.cause !== undefined) return errorClass(e.cause);
  if (e instanceof ToolError || e instanceof MimeError || e instanceof EventError) return "refused";
  return e instanceof Error && /^[A-Za-z]{0,30}Error$/.test(e.name) ? e.name : "unknown";
}

/** Notes why an account's part failed. Handlers often reword what a provider did, so the last request then says more than the error. */
export function failRun(run: Run, e: unknown): void {
  const own = errorClass(e);
  // After a request, this is an answer that is not JSON.
  const unparsed = own === "SyntaxError" && run.calls > 0;
  const vague = own === "refused" || unparsed || (run.lastFailure === "network_error" && /Error$|^unknown$/.test(own));
  run.error = (vague && run.lastFailure) || (unparsed ? "bad_response" : own);
}

const REFUSALS = new Set(["refused", "invalid_arguments", "unknown_tool"]);
const outcomeOf = (error: string) => (REFUSALS.has(error) ? "refused" : error === "timeout" ? "timeout" : "error");
const WORST_FIRST = ["error", "timeout", "refused"];

/**
 * Writes the one line of a tool call. The handbook explains the fields, so change them together.
 * A call on several accounts gives `multiple` when they are not all with one provider, and `partial` when only some failed, with the worst failure.
 */
export function logToolCall(name: string, started: number, ok: boolean, call: ToolCall): void {
  const failed = call.runs.flatMap((r) => r.error ?? []);
  const errors = ok ? [...failed] : [...failed, call.error ?? "refused"];
  const error = errors.sort((a, b) => WORST_FIRST.indexOf(outcomeOf(a)) - WORST_FIRST.indexOf(outcomeOf(b)))[0];
  const providers = new Set(call.runs.map((r) => r.provider));
  console.log(JSON.stringify({
    // A name that is not a tool is the caller's own text.
    tool: TOOL_BY_NAME.has(name) || DISCOVERY.some((t) => t.name === name) ? name : "unknown",
    provider: providers.size > 1 ? "multiple" : [...providers][0] ?? null,
    outcome: !error ? "ok" : ok && failed.length < call.runs.length ? "partial" : outcomeOf(error),
    duration_ms: Date.now() - started,
    provider_calls: call.runs.reduce((n, r) => n + r.calls, 0),
    error_class: error ?? null,
  }));
}
