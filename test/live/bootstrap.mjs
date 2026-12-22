#!/usr/bin/env node
// The one step a person does: sign the runner in once. Registers a client, waits for the browser on a loopback address and saves
// the client id and refresh token to a private file. No token is printed.
import { createHash, randomBytes } from "node:crypto";
import { createServer } from "node:http";
import { access } from "node:fs/promises";
import { resolve } from "node:path";
import { parseArgs } from "node:util";
import { checkTarget, LiveError, Refusal } from "./lib.mjs";
import { writeTokenFile } from "./mcp.mjs";

const WAIT_MS = 10 * 60_000;
const url64 = (bytes) => bytes.toString("base64url");

async function post(origin, path, headers, body) {
  let response;
  try { response = await fetch(origin + path, { method: "POST", headers, body, redirect: "manual", signal: AbortSignal.timeout(30_000) }); }
  catch { throw new LiveError("http_unreachable"); }
  if (response.status !== 200 && response.status !== 201) {
    await response.body?.cancel();
    throw new LiveError(`http_${response.status}`);
  }
  try { return await response.json(); } catch { throw new LiveError("bad_response"); }
}

/** Listens on a free loopback port. `code` settles when the browser returns with the right state. */
async function listen(state) {
  let settle;
  const code = new Promise((ok, fail) => { settle = { ok, fail }; });
  const server = createServer((request, response) => {
    const url = new URL(request.url ?? "/", "http://127.0.0.1");
    if (request.method !== "GET" || url.pathname !== "/callback" || url.searchParams.get("state") !== state) {
      response.writeHead(404).end();
      return;
    }
    const value = url.searchParams.get("code");
    response.writeHead(200, { "content-type": "text/plain; charset=utf-8", "cache-control": "no-store", "referrer-policy": "no-referrer", connection: "close" });
    response.end(value ? "Signed in. You can close this page." : "Not signed in. You can close this page.");
    if (value) settle.ok(value); else settle.fail(new LiveError("sign_in_denied"));
  });
  await new Promise((ok, fail) => { server.once("error", fail); server.listen(0, "127.0.0.1", ok); });
  const timer = setTimeout(() => settle.fail(new LiveError("sign_in_timed_out")), WAIT_MS);
  return { code, redirect: `http://127.0.0.1:${server.address().port}/callback`, close: () => { clearTimeout(timer); server.close(); server.closeAllConnections(); } };
}

async function main() {
  const { values } = parseArgs({ options: { out: { type: "string" }, force: { type: "boolean", default: false } } });
  if (!values.out) throw new Refusal("out_missing");
  const out = resolve(values.out);
  const origin = checkTarget(process.env.LIVE_URL, process.env.LIVE_ALLOWED_HOSTS, process.env.LIVE_DENIED_HOSTS);
  if (!values.force && await access(out).then(() => true, () => false)) throw new Refusal("out_exists");

  const state = url64(randomBytes(24)), verifier = url64(randomBytes(48));
  const listener = await listen(state);
  try {
    const { client_id } = await post(origin, "/oauth/register", { "content-type": "application/json" }, JSON.stringify({
      client_name: "Postie live tests", redirect_uris: [listener.redirect], grant_types: ["authorization_code", "refresh_token"], response_types: ["code"], token_endpoint_auth_method: "none",
    }));
    if (typeof client_id !== "string" || !client_id) throw new LiveError("bad_response");
    const query = new URLSearchParams({
      response_type: "code", client_id, redirect_uri: listener.redirect, scope: "mcp", state, resource: `${origin}/mcp`,
      code_challenge: url64(createHash("sha256").update(verifier).digest()), code_challenge_method: "S256",
    });
    console.log(`Open this address on this computer, choose Allow and sign in as the test server's owner:\n\n${origin}/authorize?${query}\n`);
    const code = await listener.code;
    const grant = await post(origin, "/oauth/token", { "content-type": "application/x-www-form-urlencoded" }, new URLSearchParams({
      grant_type: "authorization_code", code, redirect_uri: listener.redirect, client_id, code_verifier: verifier, resource: `${origin}/mcp`,
    }).toString());
    if (typeof grant.refresh_token !== "string" || !grant.refresh_token) throw new LiveError("bad_response");
    await writeTokenFile(out, { origin, client_id, refresh_token: grant.refresh_token });
    console.log(`Saved to ${out}. Only your user can read it. Set LIVE_TOKEN_FILE to this path.`);
  } finally {
    listener.close();
  }
}

main().catch((error) => {
  console.error(`Not signed in: ${error instanceof LiveError ? error.cls : error?.code?.startsWith?.("ERR_PARSE_ARGS") ? "bad_arguments" : "unexpected_error"}`);
  process.exitCode = error instanceof Refusal ? 3 : 1;
});
