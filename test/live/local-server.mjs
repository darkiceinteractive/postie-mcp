// The real Worker on loopback with fake providers, and the owner's browser: what local.mjs, matrix.mjs and upgrade.mjs share.
// Every request the Worker makes is answered in this process, so nothing can reach a real provider.
import assert from "node:assert/strict";
import { rmSync } from "node:fs";
import { mkdir, mkdtemp, readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { build } from "esbuild";

export const root = fileURLToPath(new URL("../../", import.meta.url));
// Miniflare is what `wrangler dev` runs on. Used directly because only it can hand every outgoing request to a function.
const { Miniflare, convertV4MiniflareOptions } = createRequire(createRequire(import.meta.url).resolve("wrangler/package.json"))("miniflare");
export const OWNER = "owner@example.test";

/** Bundles the Worker of one source tree, always with the packages installed here. */
export const bundleWorker = (tree, outfile) => build({ entryPoints: [join(tree, "src/index.ts")], bundle: true, format: "esm", platform: "neutral", conditions: ["workerd", "worker", "browser"], mainFields: ["module", "main"], external: ["cloudflare:*", "node:*"], nodePaths: [join(root, "node_modules")], target: "es2022", outfile, logLevel: "warning" });

/** Bundles the Worker and the fakes into a new scratch folder, which the caller removes. Changes to the repository root. */
export async function buildLocal(prefix) {
  process.chdir(root);
  await mkdir(".wrangler", { recursive: true });
  const scratch = resolve(await mkdtemp(`.wrangler/${prefix}-`));
  // The caller removes it when it is done. This is for a build that fails and for an interrupted run.
  process.once("exit", () => rmSync(scratch, { recursive: true, force: true }));
  const config = JSON.parse(await readFile("wrangler.jsonc", "utf8"));
  await bundleWorker(root, join(scratch, "worker.js"));
  await build({ entryPoints: ["test/live/local-fakes.ts"], bundle: true, format: "esm", platform: "node", packages: "external", outfile: join(scratch, "fakes.mjs"), logLevel: "warning" });
  return { scratch, config };
}

/** Each tag gets its own copy of the fakes, so servers that run side by side do not share state. */
export const loadFakes = (scratch, tag = "") => import(`${pathToFileURL(join(scratch, "fakes.mjs")).href}${tag && `?${tag}`}`);

export class Jar {
  cookies = new Map();
  constructor(origin) { this.origin = origin; }
  async go(path, init = {}) {
    const response = await fetch(this.origin + path, { redirect: "manual", ...init, headers: { ...init.headers, cookie: [...this.cookies].map(([k, v]) => `${k}=${v}`).join("; ") } });
    for (const line of response.headers.getSetCookie()) {
      const [pair] = line.split(";"), at = pair.indexOf("=");
      if (/max-age=0(?:;|$)/i.test(line)) this.cookies.delete(pair.slice(0, at)); else this.cookies.set(pair.slice(0, at), pair.slice(at + 1));
    }
    return response;
  }
}
export const target = (response) => new URL(response.headers.get("location"), response.url);

/** The Worker on loopback. `bindings` replaces settings, undefined removes one, and `answer` stands in for every other host. */
export const createWorker = ({ scratch, config, fakes }, { log = console.error, answer = fakes.respond, bindings, ...extra } = {}) =>
  new Miniflare(convertV4MiniflareOptions({
    // Without cf: false Miniflare fetches sample request details from the network.
    host: "127.0.0.1", port: 0, cf: false, name: "postie", modules: true, scriptPath: join(scratch, "worker.js"),
    compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
    durableObjects: { HUB: { className: "Hub", useSQLite: true } }, kvNamespaces: ["OAUTH_KV"],
    serviceBindings: { ASSETS: () => new Response("Not found", { status: 404 }) },
    outboundService: async (request) => {
      const body = ["GET", "HEAD"].includes(request.method) ? undefined : await request.arrayBuffer();
      const reply = await answer(new Request(request.url, { method: request.method, headers: [...request.headers], body })).catch((error) => {
        log(`No fake answer: ${error.message}`);
        return new Response(null, { status: 500 });
      });
      return new Response([204, 302, 304].includes(reply.status) ? null : await reply.arrayBuffer(), { status: reply.status, headers: [...reply.headers] });
    },
    bindings: Object.fromEntries(Object.entries({
      OWNER_EMAILS: OWNER, TOKEN_KEY: Buffer.from(Array.from({ length: 32 }, (_, i) => i)).toString("base64"),
      GOOGLE_CLIENT_ID: fakes.fake.clientId, GOOGLE_CLIENT_SECRET: "test-client-secret",
      MICROSOFT_CLIENT_ID: fakes.MS_CLIENT_ID, MICROSOFT_CLIENT_SECRET: fakes.MS_CLIENT_SECRET, ZOHO_CLIENT_ID: fakes.ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET: fakes.ZOHO_CLIENT_SECRET,
      GMAIL_API_BASE: "https://gmail.test", GOOGLE_API_BASE: "https://gapi.test", GOOGLE_OAUTH_BASE: "https://oauth.test", GOOGLE_AUTH_URL: "https://accounts.test/auth",
      MICROSOFT_LOGIN_BASE: "https://mslogin.test", GRAPH_API_BASE: "https://graph.test", ZOHO_ACCOUNTS_BASE: "https://zohoaccounts.test", ZOHO_MAIL_BASE: "https://zohomail.test", CHAT_API_BASE: "https://chat.test",
      ...bindings,
    }).filter(([, value]) => value !== undefined)),
    ...extra,
  }));

/** One Worker with its own state, and the owner signed in through the real pages. */
export async function startWorker(built, options) {
  const { fakes } = built;
  fakes.reset();
  const mf = createWorker(built, options);
  const origin = (await mf.ready).origin;

  const jar = new Jar(origin);
  fakes.fake.codes.owner = { sub: "owner", email: OWNER, scope: "openid email" };
  await jar.go(`/login/callback?${new URLSearchParams({ code: "owner", state: target(await jar.go("/login")).searchParams.get("state") })}`);
  return { origin, jar, stop: () => mf.dispose() };
}

/** Links one account through the real consent routes, asking for the named services. */
export async function linkAccount({ jar }, fakes, { provider, email, services, zuid }) {
  const { fake, msFake, zohoFake } = fakes;
  const asked = target(await jar.go(`/${provider}/start?services=${services.join(",")}`)).searchParams;
  const code = `link-${email}`, scope = asked.get("scope"), query = new URLSearchParams({ code, state: asked.get("state") });
  if (provider === "google") {
    fake.codes[code] = { sub: `g-${email}`, email, scope, hd: "example.test", refresh: `rt-${email}` };
    fake.calendars[email] = [{ id: email, summary: "Calendar", primary: true, accessRole: "owner", timeZone: "UTC", events: [] }];
  } else if (provider === "microsoft") msFake.codes[code] = { id: `ms-${email}`, email, scope, refresh: `msrt-${email}`, tid: "11111111-2222-3333-4444-555555555555" };
  else {
    zohoFake.codes[code] = { zuid, email, scope: scope.replace(/,/g, " ") };
    query.set("location", "au");
    zohoFake.workdriveFiles[email] = [];
  }
  const linked = target(await jar.go(`/${provider}/callback?${query}`)).searchParams.get("linked") ?? "";
  assert.ok(linked, `${provider} account was not linked`);
}

export const setSwitch = (jar, origin, sub, change) =>
  jar.go(`/api/accounts/${encodeURIComponent(sub)}/switch`, { method: "POST", headers: { origin, "content-type": "application/json" }, body: JSON.stringify(change) });

/** Plays the owner's browser for an MCP client sign-in: allows access, signs in, and returns the address the client is sent back to. */
export async function approve(origin, authorizeUrl) {
  const jar = new Jar(origin), page = await (await jar.go(authorizeUrl.slice(origin.length))).text();
  const handle = /name="handle" value="([^"]+)"/.exec(page)[1];
  const google = target(await jar.go("/authorize", { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ handle, decision: "approve" }) }));
  return target(await jar.go(`/login/callback?${new URLSearchParams({ code: "owner", state: google.searchParams.get("state") })}`));
}
