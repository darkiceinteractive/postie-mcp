// Signs in to the built bundle on real workerd, over an http and an https PUBLIC_URL. Run after `npm run build:selfhost`.
// TLS ends in front of workerd, so the https case is what a proxy sends on: plain http with the public Host header.
import { spawn } from "node:child_process";
import { createHash } from "node:crypto";
import { once } from "node:events";
import { cpSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import http from "node:http";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const workerd = createRequire(import.meta.url)("workerd").default;
const OWNER = "owner@example.test";
const CLIENT_ID = "test-client.apps.googleusercontent.com";
const b64u = (value) => Buffer.from(value).toString("base64url");

async function listen(server) {
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  return server.address().port;
}

async function freePort() {
  const server = http.createServer();
  const port = await listen(server);
  server.close();
  return port;
}

const google = http.createServer((req, res) => {
  req.resume();
  req.on("end", () => {
    const claims = { iss: "https://accounts.google.com", aud: CLIENT_ID, exp: Math.floor(Date.now() / 1000) + 600, email: OWNER, email_verified: true, sub: "g-1" };
    res.setHeader("content-type", "application/json");
    res.end(JSON.stringify({ access_token: "at", expires_in: 3600, scope: "openid email", id_token: `x.${b64u(JSON.stringify(claims))}.y` }));
  });
});
const googlePort = await listen(google);

// The shipped config, with only an outbound network added so the Worker can reach the fake sign-in on loopback.
const dir = mkdtempSync(join(tmpdir(), "selfhost-check-"));
for (const path of ["selfhost", "dist/worker.js"]) cpSync(join(root, path), join(dir, path), { recursive: true });
const shipped = readFileSync(join(root, "workerd.capnp"), "utf8");
const config = shipped.replace("services = [", 'services = [\n    (name = "internet", network = (allow = ["public", "private", "local"])),');
if (config === shipped) throw new Error("workerd.capnp no longer has the services list this check edits");
writeFileSync(join(dir, "workerd.capnp"), config);

async function start(publicUrl, areas) {
  const port = await freePort();
  const state = join(dir, `state-${port}`);
  mkdirSync(state);
  const proc = spawn(workerd, ["serve", "workerd.capnp", "--experimental", "--socket-addr", `http=127.0.0.1:${port}`,
    "--directory-path", `assets=${join(root, "public")}`, "--directory-path", `state=${state}`], {
    cwd: dir,
    stdio: ["ignore", "inherit", "inherit"],
    env: { PATH: process.env.PATH, ...(areas === undefined ? {} : { POSTIE_AREAS: areas }),
      OWNER_EMAILS: OWNER, TOKEN_KEY: Buffer.alloc(32, 7).toString("base64"), GOOGLE_CLIENT_ID: CLIENT_ID,
      GOOGLE_CLIENT_SECRET: "test-client-secret", PUBLIC_URL: publicUrl ?? `http://127.0.0.1:${port}`,
      GOOGLE_OAUTH_BASE: `http://127.0.0.1:${googlePort}`, GOOGLE_AUTH_URL: "https://accounts.test/auth" },
  });
  // A bad PUBLIC_URL is refused by the server, so the check itself falls back to the loopback address.
  const url = new URL(URL.canParse(publicUrl) ? publicUrl : `http://127.0.0.1:${port}`);
  const call = (path, { method = "GET", headers = {}, body } = {}) => new Promise((resolve, reject) => {
    const req = http.request({ host: "127.0.0.1", port, path, method, agent: false, headers: { host: url.host, "x-forwarded-proto": url.protocol.slice(0, -1), ...headers } }, (res) => {
      let text = "";
      res.on("data", (chunk) => (text += chunk));
      res.on("end", () => resolve({ status: res.statusCode, headers: res.headers, text }));
    });
    req.on("error", reject);
    req.setTimeout(30_000, () => req.destroy(new Error(`timeout on ${path}`)));
    req.end(body);
  });
  const stop = async () => {
    if (proc.exitCode !== null || proc.signalCode) return;
    const kill = setTimeout(() => proc.kill("SIGKILL"), 3000);
    proc.kill("SIGTERM");
    await once(proc, "exit");
    clearTimeout(kill);
  };
  for (let attempt = 0; ; attempt++) {
    if (proc.exitCode !== null) throw new Error("workerd exited");
    try {
      await call("/privacy");
      break;
    } catch (error) {
      if (attempt === 100) {
        await stop();
        throw error;
      }
      await new Promise((done) => setTimeout(done, 100));
    }
  }
  return { call, stop, origin: url.origin };
}

async function signIn({ call, origin }) {
  const jar = new Map();
  const go = async (path, options = {}) => {
    const res = await call(path, { ...options, headers: { ...options.headers, cookie: [...jar].map(([k, v]) => `${k}=${v}`).join("; ") } });
    for (const line of res.headers["set-cookie"] ?? []) {
      const [pair] = line.split(";");
      jar.set(pair.slice(0, pair.indexOf("=")), pair.slice(pair.indexOf("=") + 1));
    }
    return res;
  };
  const form = { "content-type": "application/x-www-form-urlencoded" };
  const redirect_uri = "https://client.test/cb";
  const client = JSON.parse((await go("/oauth/register", { method: "POST", headers: { "content-type": "application/json" },
    body: JSON.stringify({ client_name: "check", redirect_uris: [redirect_uri], token_endpoint_auth_method: "none", grant_types: ["authorization_code", "refresh_token"] }) })).text);
  const verifier = "v".repeat(60);
  const query = new URLSearchParams({ response_type: "code", client_id: client.client_id, redirect_uri, scope: "mcp", state: "s",
    code_challenge: createHash("sha256").update(verifier).digest("base64url"), code_challenge_method: "S256", resource: `${origin}/mcp` });
  const consent = await go(`/authorize?${query}`);
  const handle = /name="handle" value="([^"]+)"/.exec(consent.text)?.[1];
  if (!handle) throw new Error(`no consent page: ${consent.status}`);
  const approve = await go("/authorize", { method: "POST", headers: form, body: new URLSearchParams({ handle, decision: "approve" }).toString() });
  const state = new URL(approve.headers.location).searchParams.get("state");
  const back = await go(`/login/callback?code=c&state=${encodeURIComponent(state)}`);
  const code = new URL(back.headers.location).searchParams.get("code");
  const token = await go("/oauth/token", { method: "POST", headers: form,
    body: new URLSearchParams({ grant_type: "authorization_code", code, redirect_uri, client_id: client.client_id, code_verifier: verifier, resource: `${origin}/mcp` }).toString() });
  return JSON.parse(token.text).access_token;
}

let failed = 0;
const check = (name, ok, detail = "") => {
  if (!ok) failed++;
  console.log(`${ok ? "ok  " : "FAIL"} ${name}${ok || !detail ? "" : `: ${detail}`}`);
};

try {
  for (const [publicUrl, areas] of [[undefined, undefined], ["https://mail.example.test", undefined], [undefined, "mail"]]) {
    const server = await start(publicUrl, areas);
    const label = areas ? "mail only" : publicUrl ? "https PUBLIC_URL behind a proxy" : "http loopback";
    try {
      const meta = JSON.parse((await server.call("/.well-known/oauth-authorization-server")).text);
      check(`${label}: discovery names the public address`, meta.issuer === server.origin && meta.token_endpoint === `${server.origin}/oauth/token`, `issuer ${meta.issuer}`);
      const token = await signIn(server);
      check(`${label}: sign-in gives a token`, !!token);
      const list = await server.call("/mcp", { method: "POST", headers: { authorization: `Bearer ${token}`, "content-type": "application/json", accept: "application/json, text/event-stream" },
        body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/list" }) });
      check(`${label}: /mcp accepts that token`, list.status === 200, `${list.status} ${list.headers["www-authenticate"]}`);
      if (list.status === 200) {
        const data = /^data: (.+)$/m.exec(list.text)?.[1] ?? list.text;
        const names = new Set(JSON.parse(data).result.tools.map(tool => tool.name));
        check(`${label}: includes mail`, names.has("search"));
        const otherAreas = ["list_events", "search_files", "search_contacts", "list_tasks", "read_document", "get_workbook", "get_presentation", "list_chat_spaces"];
        check(`${label}: respects POSTIE_AREAS`, otherAreas.every(name => names.has(name) === (areas === undefined)));
      }
      // A path starting with // must stay a path, not become the host of the rebuilt request.
      const other = await server.call("//other.example.test/privacy");
      check(`${label}: a double slash path is not another host`, other.status === 404, `${other.status}`);
    } finally {
      await server.stop();
    }
  }
  const server = await start("mail.example.test");
  const answer = await server.call("/");
  await server.stop();
  check("a PUBLIC_URL that is not a full address: says how to correct it", answer.status === 503 && /^PUBLIC_URL must be a full address/.test(answer.text), `${answer.status} ${answer.text}`);
} finally {
  google.close();
  rmSync(dir, { recursive: true, force: true });
}
process.exitCode = failed ? 1 : 0;
