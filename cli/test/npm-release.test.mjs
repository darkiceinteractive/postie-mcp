import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { once } from "node:events";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { promisify } from "node:util";
import { confirm, integrityOf, pack, publish } from "../../scripts/npm-release.mjs";

// The workflow runs on Linux. On Windows npm is a .cmd file, which execFile cannot start.
const unix = { skip: process.platform === "win32" && "the release workflow runs on Linux", timeout: 60_000 };

/**
 * A registry that holds packages in memory, so that the real npm command can publish to it and install from it.
 * `answer` is its HTTP status for a publish. `hold` is how many reads miss a new version, `stale` how many of an installer's reads do, and
 * `late` how many downloads fail.
 */
async function registry(t, { answer = 201, hold = 0, stale = 0, late = 0 } = {}) {
  const docs = {}, files = {}, puts = [];
  const npm = { down: false, reads: 0 };
  let old = {}, held = 0, cached = 0;
  const server = createServer(async (req, res) => {
    const path = decodeURIComponent(req.url.split("?")[0]).slice(1);
    const json = (status, body) => res.writeHead(status, { "content-type": "application/json" }).end(JSON.stringify(body));
    if (req.method === "PUT") {
      const chunks = [];
      for await (const chunk of req) chunks.push(chunk);
      const body = JSON.parse(Buffer.concat(chunks));
      puts.push(body["dist-tags"]);
      if (answer === 403) return json(403, { error: "you may not publish this package" });
      if (docs[path]?.versions[Object.keys(body.versions)[0]]) return json(403, { error: "You cannot publish over the previously published versions: 0.3.0." });
      old = structuredClone(docs[path]);
      [held, cached] = [hold, stale];
      const [[file, { data }]] = Object.entries(body._attachments);
      files[file] = Buffer.from(data, "base64");
      const doc = docs[path] ??= { name: path, versions: {}, "dist-tags": {} };
      for (const v of Object.values(body.versions)) {
        v.dist.tarball = `${url}/files/${file}`;
        doc.versions[v.version] = v;
      }
      Object.assign(doc["dist-tags"], body["dist-tags"]);
      return json(answer, {});
    }
    if (path.startsWith("files/")) return late-- > 0 ? json(404, { error: "not found" }) : res.end(files[path.slice(6)]);
    npm.reads++;
    if (npm.down) return json(503, { error: "down" });
    const misses = held > 0 ? held-- : !req.url.endsWith("?write=true") && cached > 0 ? cached-- : 0;
    const doc = misses ? old : docs[path];
    return doc ? json(200, doc) : json(404, { error: "not found" });
  }).listen(0, "127.0.0.1");
  await once(server, "listening");
  const url = `http://127.0.0.1:${server.address().port}`;
  const root = mkdtempSync(join(tmpdir(), "postie-release-"));
  t.after(() => { server.closeAllConnections(); server.close(); rmSync(root, { recursive: true, force: true }); });

  const env = { ...process.env, npm_config_registry: url, npm_config_cache: join(root, "cache"), npm_config_userconfig: join(root, "npmrc"), npm_config_fetch_retries: "0" };
  for (const name of Object.keys(env)) if (/^(ACTIONS_ID_TOKEN|NODE_AUTH_TOKEN|npm_config_(tag|offline))/i.test(name)) delete env[name];
  writeFileSync(join(root, "npmrc"), `//127.0.0.1:${server.address().port}/:_authToken=test\n`);
  const project = async (version, answer = version) => {
    const cwd = join(root, `${version}-${answer}`);
    mkdirSync(cwd);
    writeFileSync(join(cwd, "package.json"), JSON.stringify({ name: "postie-mcp", version, bin: "bin.mjs", files: ["bin.mjs"], scripts: { prepack: "exit 1", prepublishOnly: "exit 1" } }));
    writeFileSync(join(cwd, "bin.mjs"), `#!/usr/bin/env node\nconsole.log(${JSON.stringify(answer)});\n`);
    const at = { cwd, env };
    return { ...at, expected: integrityOf(await pack(at), cwd), channel: "stable" };
  };
  return { docs, puts, npm, project };
}
const quick = { tries: 3, wait: 1 };

test("a release is published once, is confirmed, and can be run again", unix, async (t) => {
  const { docs, puts, project } = await registry(t);
  const release = await project("0.3.0");
  assert.match(release.expected, /^sha512-/);
  assert.equal(await publish(release), "published");
  assert.equal(docs["postie-mcp"].versions["0.3.0"].dist.integrity, release.expected);
  assert.deepEqual(docs["postie-mcp"]["dist-tags"], { latest: "0.3.0" });
  await confirm(release, quick);

  assert.equal(await publish(release), "already there");
  await confirm(release, quick);
  assert.equal(puts.length, 1);
});

test("an alpha goes out under its own tag and leaves latest alone", unix, async (t) => {
  const { docs, project } = await registry(t);
  await publish(await project("0.2.3"));
  const alpha = { ...await project("0.3.0-alpha.1"), channel: "alpha" };
  await publish(alpha);
  await confirm(alpha, quick);
  assert.deepEqual(docs["postie-mcp"]["dist-tags"], { latest: "0.2.3", alpha: "0.3.0-alpha.1" });
});

test("nothing is published when the package is not the one that was tested, or the channel is unknown", unix, async (t) => {
  const { puts, project } = await registry(t);
  const release = await project("0.3.0");
  for (const expected of ["", undefined, `sha512-${createHash("sha512").update("other").digest("base64")}`]) {
    await assert.rejects(publish({ ...release, expected }), /not the package that was tested/);
  }
  for (const channel of ["", undefined, "beta"]) await assert.rejects(publish({ ...release, channel }), /Unknown channel/);
  assert.equal(puts.length, 0);
});

test("a version that npm has with other contents stops the release", unix, async (t) => {
  const { puts, project } = await registry(t);
  await publish(await project("0.3.0"));
  const other = await project("0.3.0", "something else");
  await assert.rejects(publish(other), /already has a different 0\.3\.0/);
  await assert.rejects(confirm(other, quick), /already has a different 0\.3\.0/);
  assert.equal(puts.length, 1);
});

test("an older line never takes latest back", unix, async (t) => {
  const { docs, puts, project } = await registry(t);
  await publish(await project("0.10.0"));
  await assert.rejects(publish(await project("0.9.1")), /latest is 0\.10\.0/);
  assert.deepEqual(docs["postie-mcp"]["dist-tags"], { latest: "0.10.0" });
  assert.equal(puts.length, 1);
});

test("a publish whose answer is lost counts when npm has the package, and is left to confirm when npm holds it back", unix, async (t) => {
  const quickly = await registry(t, { answer: 502, stale: 4 });
  const release = await quickly.project("0.3.0");
  assert.equal(await publish(release), "published");
  await confirm(release, { tries: 6, wait: 1 });

  for (const answer of [502, 409]) {
    const slowly = await registry(t, { answer, hold: 5 });
    const held = await slowly.project("0.3.0");
    assert.match(await publish(held), /confirm will tell/);
    // The run started again while npm still holds the package: npm refuses the same version.
    assert.match(await publish(held), /confirm will tell/);
    assert.equal(slowly.puts.length, 2);
    await confirm(held, { tries: 6, wait: 1 });
  }
});

test("a publish that npm refuses fails, and so does one while npm is down", unix, async (t) => {
  const refusing = await registry(t, { answer: 403 });
  await assert.rejects(publish(await refusing.project("0.3.0")), /you may not publish/);
  const { npm, puts, project } = await registry(t);
  const release = await project("0.3.0");
  npm.down = true;
  await assert.rejects(publish(release), /npm answered 503/);
  await assert.rejects(confirm(release, quick), /npm answered 503/);
  assert.equal(puts.length, 0);
});

test("latest is read from the registry and not from an old copy", unix, async (t) => {
  const { puts, project } = await registry(t, { stale: 9 });
  await publish(await project("0.3.0"));
  await assert.rejects(publish(await project("0.2.4")), /latest is 0\.3\.0/);
  assert.equal(puts.length, 1);
});

test("confirm waits for npm to catch up, and fails when it does not or when the package does not run", unix, async (t) => {
  const { project, docs, npm } = await registry(t, { hold: 2, late: 1 });
  const release = await project("0.3.0");
  await publish(release);
  await confirm(release, { tries: 4, wait: 1 });

  docs["postie-mcp"]["dist-tags"].latest = "0.2.3";
  await assert.rejects(confirm(release, quick), /latest is 0\.2\.3/);
  docs["postie-mcp"]["dist-tags"].latest = "0.3.1";
  await confirm(release, quick);
  await assert.rejects(confirm(await project("0.4.0"), quick), /does not have 0\.4\.0/);

  npm.reads = 0;
  await assert.rejects(confirm(await project("0.3.0", "something else"), quick), /already has a different/);
  assert.equal(npm.reads, 1);

  const broken = await project("0.5.0", "not a version");
  await publish(broken);
  await assert.rejects(confirm(broken, { tries: 5, wait: 1 }), /answered "not a version"/);
});

test("the workflow's own commands publish, and then confirm", unix, async (t) => {
  const { docs, project } = await registry(t);
  const { cwd, env, expected } = await project("0.3.0");
  const script = join(import.meta.dirname, "../../scripts/npm-release.mjs");
  const job = (step, more) => promisify(execFile)(process.execPath, [script, step], { cwd, env: { ...env, EXPECTED: expected, CHANNEL: "stable", ...more } });
  await assert.rejects(job("publish", { EXPECTED: "" }), /not the package that was tested/);
  await assert.rejects(job("toString"), /Use publish or confirm/);
  assert.match((await job("publish")).stdout, /publish: published/);
  assert.equal(docs["postie-mcp"].versions["0.3.0"].dist.integrity, expected);
  assert.match((await job("confirm")).stdout, /confirm: npm gives out the tested package, and it runs/);
});
