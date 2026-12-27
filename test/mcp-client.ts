import { exports } from "cloudflare:workers";
import { expect } from "vitest";
import { fake, OWNER } from "./fake-google";

export const ORIGIN = "https://example.com";
export const send = (path: string, init?: RequestInit) => exports.default.fetch(new Request(`${ORIGIN}${path}`, { redirect: "manual", ...init }));

export class Jar {
  private c = new Map<string, string>();
  absorb(res: Response) {
    for (const line of res.headers.getSetCookie()) {
      const [pair, ...attrs] = line.split(";");
      const i = pair.indexOf("=");
      const name = pair.slice(0, i);
      const value = pair.slice(i + 1);
      if (!value || attrs.some((a) => a.trim().toLowerCase() === "max-age=0")) this.c.delete(name);
      else this.c.set(name, value);
    }
  }
  header() {
    return [...this.c].map(([k, v]) => `${k}=${v}`).join("; ");
  }
}

export async function go(jar: Jar, path: string, init: RequestInit = {}) {
  const res = await send(path, { ...init, headers: { ...(init.headers as object), cookie: jar.header() } });
  jar.absorb(res);
  return res;
}

export async function uiLogin(email: string, code = "code-ui") {
  const jar = new Jar();
  fake.codes[code] = { sub: `g-${email}`, email, scope: "openid email" };
  const start = await go(jar, "/login");
  expect(start.status).toBe(302);
  const target = new URL(start.headers.get("location")!);
  const cb = await go(jar, `/login/callback?code=${code}&state=${encodeURIComponent(target.searchParams.get("state")!)}`);
  return { jar, start, cb };
}

export const b64u = (b: ArrayBuffer) => btoa(String.fromCharCode(...new Uint8Array(b))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");

/** Pass the client of an earlier sign-in to sign the same client in again. */
export async function mcpSignIn(email: string, clientName = "Test client", resourcePath = "/mcp", known?: string) {
  const reg = known ? null : await send("/oauth/register", {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({ client_name: clientName, redirect_uris: ["https://client.test/cb"], grant_types: ["authorization_code", "refresh_token"], response_types: ["code"], token_endpoint_auth_method: "none" }),
  });
  const client = reg ? (await reg.json()) as { client_id: string } : { client_id: known! };
  const verifier = "v".repeat(60);
  const challenge = b64u(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)));
  const q = new URLSearchParams({ response_type: "code", client_id: client.client_id, redirect_uri: "https://client.test/cb", scope: "mcp", state: "st1", code_challenge: challenge, code_challenge_method: "S256", resource: `${ORIGIN}${resourcePath}` });
  const jar = new Jar();
  const consent = await go(jar, `/authorize?${q}`);
  const html = await consent.text();
  const handle = /name="handle" value="([^"]+)"/.exec(html)?.[1];
  const approve = await go(jar, "/authorize", { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ handle: handle!, decision: "approve" }) });
  const google = new URL(approve.headers.get("location")!);
  fake.codes["code-mcp"] = { sub: `g-${email}`, email, scope: "openid email" };
  const cb = await go(jar, `/login/callback?code=code-mcp&state=${encodeURIComponent(google.searchParams.get("state")!)}`);
  return { consent, html, approve, google, cb, jar, client, verifier };
}

export async function authorize(email = OWNER, resourcePath = "/mcp", known?: string) {
  const s = await mcpSignIn(email, "Test client", resourcePath, known);
  const back = new URL(s.cb.headers.get("location")!);
  const tok = await send("/oauth/token", {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ grant_type: "authorization_code", code: back.searchParams.get("code")!, redirect_uri: "https://client.test/cb", client_id: s.client.client_id, code_verifier: s.verifier, resource: `${ORIGIN}${resourcePath}` }),
  });
  expect(tok.status).toBe(200);
  const grant = await tok.json() as { access_token: string; refresh_token: string };
  return { ...grant, client_id: s.client.client_id };
}

export async function bearer(email = OWNER, resourcePath = "/mcp") {
  return (await authorize(email, resourcePath)).access_token;
}

export async function rpc(token: string, method: string, params: object = {}, path = "/mcp") {
  const res = await send(path, {
    method: "POST",
    headers: { authorization: `Bearer ${token}`, "content-type": "application/json", accept: "application/json, text/event-stream" },
    body: JSON.stringify({ jsonrpc: "2.0", id: 1, method, params }),
  });
  const text = await res.text();
  const data = text.startsWith("event:") || text.includes("\ndata:") ? text.split("\n").find((l) => l.startsWith("data:"))!.slice(5) : text;
  return { res, body: JSON.parse(data) };
}
