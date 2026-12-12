import { spawn } from "node:child_process";
import { readFile, mkdir, writeFile } from "node:fs/promises";
import { build } from "esbuild";

const ids = { GOOGLE_CLIENT_ID: "test-client.apps.googleusercontent.com", MICROSOFT_CLIENT_ID: "11111111-2222-3333-4444-555555555555" };
for (const [name, expected] of Object.entries(ids)) {
  if (process.env[name] && process.env[name] !== expected) throw new Error(`${name} is configured with a non-demo value`);
}
for (const file of [".dev.vars", ".dev.vars.local", ".env", ".env.local"]) {
  const contents = await readFile(file, "utf8").catch((error) => error.code === "ENOENT" ? "" : Promise.reject(error));
  for (const [name, expected] of Object.entries(ids)) {
    const match = contents.match(new RegExp(`^\\s*(?:export\\s+)?${name}\\s*=\\s*["']?([^"'\\s#]+)`, "m"));
    if (match && match[1] !== expected) throw new Error(`${name} in ${file} is configured with a non-demo value`);
  }
}
await mkdir(".wrangler/demo", { recursive: true });
await build({ entryPoints: ["scripts/fake-server.ts"], bundle: true, platform: "node", format: "esm", packages: "external", outfile: ".wrangler/demo/fake-server.mjs" });
const vars = {
  DEMO_MODE: "1", OWNER_EMAILS: "owner@example.test", TOKEN_KEY: "AAECAwQFBgcICQoLDA0ODxAREhMUFRYXGBkaGxwdHh8=",
  ...ids, GOOGLE_CLIENT_SECRET: "fake-google-secret", MICROSOFT_CLIENT_SECRET: "fake-entra-secret-value",
  PUBLIC_URL: "http://127.0.0.1:8791",
  GMAIL_API_BASE: "http://127.0.0.1:8792/gmail", GOOGLE_API_BASE: "http://127.0.0.1:8792/gapi",
  GOOGLE_OAUTH_BASE: "http://127.0.0.1:8792/oauth", GOOGLE_AUTH_URL: "http://127.0.0.1:8792/auth",
  MICROSOFT_LOGIN_BASE: "http://127.0.0.1:8792/mslogin", GRAPH_API_BASE: "http://127.0.0.1:8792/graph",
};
await writeFile(".wrangler/demo/demo.env", Object.entries(vars).map(([key, value]) => `${key}=${value}`).join("\n") + "\n");
const fake = spawn(process.execPath, [".wrangler/demo/fake-server.mjs"], { stdio: "inherit" });
const worker = spawn(process.execPath, ["node_modules/wrangler/bin/wrangler.js", "dev", "--local", "--ip", "127.0.0.1", "--port", "8791", "--persist-to", ".wrangler/demo", "--env-file", ".wrangler/demo/demo.env"], { stdio: "inherit" });
let stopped = false;
function stop(code) { if (stopped) return; stopped = true; fake.kill(); worker.kill(); process.exitCode = code; }
fake.on("exit", (code) => stop(code || 1));
worker.on("exit", (code) => stop(code || 1));
process.on("SIGINT", () => stop(0));
process.on("SIGTERM", () => stop(0));
for (let attempt = 0; attempt < 120 && !stopped; attempt++) {
  try {
    const response = await fetch("http://127.0.0.1:8791/__demo/setup", { method: "POST" });
    if (!response.ok) throw new Error(`Demo setup failed: ${response.status}`);
    console.log("Demo ready at http://127.0.0.1:8791/");
    break;
  } catch (error) {
    if (attempt === 119 || (error instanceof Error && error.message.startsWith("Demo setup failed"))) { console.error(error); stop(1); }
    else await new Promise((resolve) => setTimeout(resolve, 500));
  }
}
