import { test } from "node:test";
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdir, unlink } from "node:fs/promises";
import { build } from "esbuild";

test("fake HTTP adapter keeps OneDrive transfers on loopback and limits requests", { timeout: 30_000 }, async () => {
  await mkdir(".wrangler/demo", { recursive: true });
  const output = `.wrangler/demo/fake-adapter-test-${process.pid}.mjs`;
  await build({ entryPoints: ["scripts/fake-server.ts"], bundle: true, platform: "node", format: "esm", packages: "external", outfile: output });
  const child = spawn(process.execPath, [output], { env: { ...process.env, POSTIE_FAKE_PORT: "0" }, stdio: ["ignore", "pipe", "pipe"] });
  try {
    const port = await new Promise((resolve, reject) => {
      let outputText = "";
      const timer = setTimeout(() => reject(new Error("Fake adapter did not start")), 10_000);
      child.once("error", (error) => { clearTimeout(timer); reject(error); });
      child.once("exit", (code) => { clearTimeout(timer); reject(new Error(`Fake adapter exited ${code}`)); });
      child.stdout.on("data", (chunk) => {
        outputText += chunk;
        const match = /Fake provider listening on (\d+)/.exec(outputText);
        if (match) { clearTimeout(timer); resolve(Number(match[1])); }
      });
    });
    const base = `http://127.0.0.1:${port}`;
    const ready = await fetch(`${base}/__ready`, { redirect: "manual" });
    assert.equal(ready.status, 200);
    assert.deepEqual(await ready.json(), { ready: true });
    const authorization = "Bearer msat-msrt-microsoft@example.test";
    const download = await fetch(`${base}/graph/v1.0/me/drive/items/f1/content`, { headers: { authorization }, redirect: "manual" });
    assert.equal(download.status, 302);
    const downloadUrl = new URL(download.headers.get("location"));
    assert.equal(downloadUrl.origin, base);
    assert.match(downloadUrl.pathname, /^\/download\//);
    const downloaded = await fetch(downloadUrl, { redirect: "manual" });
    assert.equal(downloaded.status, 200);
    assert.equal(await downloaded.text(), "A sample file.");

    const session = await fetch(`${base}/graph/v1.0/me/drive/root:/test.txt:/createUploadSession`, {
      method: "POST", headers: { authorization, "content-type": "application/json" },
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "rename" } }),
    });
    assert.equal(session.status, 200);
    const uploadUrl = new URL((await session.json()).uploadUrl);
    assert.equal(uploadUrl.origin, base);
    assert.match(uploadUrl.pathname, /^\/upload\/session\//);
    const uploaded = await fetch(uploadUrl, { method: "PUT", headers: { "content-range": "bytes 0-3/4" }, body: "test", redirect: "manual" });
    assert.equal(uploaded.status, 201);
    assert.equal((await uploaded.json()).name, "test.txt");

    const tooLarge = await fetch(`${base}/upload/session/1`, { method: "PUT", body: new Uint8Array(2_000_001), redirect: "manual" });
    assert.equal(tooLarge.status, 413);
  } finally {
    child.kill();
    await unlink(output).catch(() => {});
  }
});
