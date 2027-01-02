// A black-box MCP client for a deployed server: streamable HTTP over fetch, with the OAuth refresh grant.
// Tokens stay in this object and in the token file. Errors carry a class only.
import { chmod, readFile, rename, writeFile } from "node:fs/promises";
import { classify, LiveError, retryAfterMs } from "./lib.mjs";

const PROTOCOL = "2025-11-25";
const TIMEOUT_MS = 90_000;
const MAX_WAIT_MS = 120_000;
const MAX_TRIES = 4;

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

/** The saved credentials, or null when there is no file yet. A file for another server is refused, so its token is never sent here. */
export async function readTokenFile(path, origin) {
  let text;
  try { text = await readFile(path, "utf8"); } catch (error) {
    if (error.code === "ENOENT") return null;
    throw new LiveError("token_file_unreadable");
  }
  let saved;
  try { saved = JSON.parse(text); } catch { throw new LiveError("token_file_invalid"); }
  if (typeof saved?.client_id !== "string" || typeof saved.refresh_token !== "string") throw new LiveError("token_file_invalid");
  if (saved.origin !== origin) throw new LiveError("token_file_other_server");
  return saved;
}

/** Replaces the file in one step, so an interrupted run cannot leave half a token behind. */
export async function writeTokenFile(path, { origin, client_id, refresh_token }) {
  const next = `${path}.${process.pid}.tmp`;
  await writeFile(next, `${JSON.stringify({ origin, client_id, refresh_token }, null, 2)}\n`, { mode: 0o600 });
  await chmod(next, 0o600);
  await rename(next, path);
}

function parseReply(text, type, id) {
  const read = (s) => { try { return JSON.parse(s); } catch { throw new LiveError("bad_response"); } };
  if (!type.includes("text/event-stream")) return read(text);
  for (const frame of text.split(/\r?\n\r?\n/)) {
    const data = frame.split(/\r?\n/).filter((l) => l.startsWith("data:")).map((l) => l.slice(5).trimStart()).join("\n");
    if (!data) continue;
    const message = read(data);
    if (message.id === id) return message;
  }
  throw new LiveError("bad_response");
}

export class McpClient {
  #access = "";
  #refresh = "";
  #clientId = "";
  #id = 0;
  #last = 0;

  constructor({ origin, clientId = "", refreshToken = "", tokenFile = "", delayMs = 300, fetcher = fetch }) {
    this.origin = origin;
    this.tokenFile = tokenFile;
    this.delayMs = delayMs;
    this.fetcher = fetcher;
    this.#clientId = clientId;
    this.#refresh = refreshToken;
  }

  /** The token file wins over the environment, since it holds the newest token after the first run. */
  async signIn() {
    if (this.tokenFile) {
      const saved = await readTokenFile(this.tokenFile, this.origin);
      if (saved) {
        if (this.#clientId && this.#clientId !== saved.client_id) throw new LiveError("token_file_other_client");
        this.#clientId = saved.client_id;
        this.#refresh = saved.refresh_token;
      }
    }
    if (!this.#clientId || !this.#refresh) throw new LiveError("credentials_missing");
    await this.#renew();
  }

  async #renew() {
    const form = { grant_type: "refresh_token", client_id: this.#clientId, refresh_token: this.#refresh, resource: `${this.origin}/mcp` };
    const { status, text } = await this.#send("/oauth/token", { "content-type": "application/x-www-form-urlencoded" }, new URLSearchParams(form).toString(), true);
    if (status === 400 || status === 401) throw new LiveError("sign_in_refused");
    if (status !== 200) throw new LiveError(`http_${status}`);
    let grant;
    try { grant = JSON.parse(text); } catch { throw new LiveError("bad_response"); }
    if (typeof grant.access_token !== "string" || !grant.access_token) throw new LiveError("bad_response");
    this.#access = grant.access_token;
    if (typeof grant.refresh_token === "string" && grant.refresh_token && grant.refresh_token !== this.#refresh) {
      this.#refresh = grant.refresh_token;
      if (this.tokenFile) await writeTokenFile(this.tokenFile, { origin: this.origin, client_id: this.#clientId, refresh_token: this.#refresh });
    }
  }

  /** One request at a time, spaced out. A 429 was not carried out, so it is always repeated; a 503 only when repeating is harmless. */
  async #send(path, headers, body, repeatable) {
    for (let attempt = 1; ; attempt++) {
      const wait = this.#last + this.delayMs - Date.now();
      if (wait > 0) await sleep(wait);
      let response, text;
      try {
        response = await this.fetcher(this.origin + path, { method: "POST", headers, body, redirect: "manual", signal: AbortSignal.timeout(TIMEOUT_MS) });
        text = await response.text();
      } catch (error) {
        throw new LiveError(error?.name === "TimeoutError" ? "http_timeout" : "http_unreachable");
      } finally {
        this.#last = Date.now();
      }
      if ((response.status === 429 || (response.status === 503 && repeatable)) && attempt < MAX_TRIES) {
        const pause = retryAfterMs(response.headers.get("retry-after")) ?? 2000 * 2 ** (attempt - 1);
        if (pause > MAX_WAIT_MS) throw new LiveError(`http_${response.status}`);
        await sleep(pause);
        continue;
      }
      return { status: response.status, text, type: response.headers.get("content-type") ?? "" };
    }
  }

  async #post(message, repeatable) {
    const headers = () => ({ authorization: `Bearer ${this.#access}`, "content-type": "application/json", accept: "application/json, text/event-stream", "mcp-protocol-version": PROTOCOL });
    const body = JSON.stringify(message);
    let reply = await this.#send("/mcp", headers(), body, repeatable);
    // The access token is checked before anything runs, so a 401 is safe to repeat.
    if (reply.status === 401) {
      await this.#renew();
      reply = await this.#send("/mcp", headers(), body, repeatable);
    }
    return reply;
  }

  async rpc(method, params = {}, repeatable = true) {
    const id = ++this.#id;
    const reply = await this.#post({ jsonrpc: "2.0", id, method, params }, repeatable);
    if (reply.status !== 200) throw new LiveError(`http_${reply.status}`);
    const message = parseReply(reply.text, reply.type, id);
    if (message.error) throw new LiveError(`rpc_${Math.abs(Number(message.error.code) || 0)}`);
    if (!message.result) throw new LiveError("bad_response");
    return message.result;
  }

  /** Returns the server's version. Throws version_mismatch when `expected` is given and differs. */
  async initialize(expected = "") {
    const { serverInfo } = await this.rpc("initialize", { protocolVersion: PROTOCOL, capabilities: {}, clientInfo: { name: "postie-live-tests", version: "1" } });
    if (serverInfo?.name !== "postie") throw new LiveError("not_postie");
    if (expected && serverInfo.version !== expected) throw new LiveError("version_mismatch");
    const ready = await this.#post({ jsonrpc: "2.0", method: "notifications/initialized" }, true);
    if (ready.status !== 202) throw new LiveError(`http_${ready.status}`);
    return String(serverInfo.version ?? "");
  }

  async listTools() {
    const { tools } = await this.rpc("tools/list");
    if (!Array.isArray(tools) || !tools.length) throw new LiveError("no_tools");
    return tools;
  }

  /** { ok, data } on success, { ok: false, cls } when the tool refused or failed. A write is never repeated after an unclear answer. */
  async callTool(name, args, readOnly) {
    const result = await this.rpc("tools/call", { name, arguments: args }, readOnly);
    const text = result.content?.[0]?.text;
    if (typeof text !== "string") throw new LiveError("bad_response");
    if (result.isError) return { ok: false, cls: classify(text) };
    try { return { ok: true, data: JSON.parse(text) }; } catch { throw new LiveError("bad_response"); }
  }
}
