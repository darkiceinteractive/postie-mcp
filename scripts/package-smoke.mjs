import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { appendFileSync, mkdtempSync, mkdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { build } from "esbuild";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const manifest = JSON.parse(readFileSync(join(root, "package.json"), "utf8"));
assert.equal(manifest.name, "postie-mcp");
const online = process.env.POSTIE_FETCH_DEPENDENCIES === "1";
const scratch = mkdtempSync(join(tmpdir(), "postie-package-smoke-"));
const env = { ...process.env, npm_config_userconfig: join(scratch, "user.npmrc"), npm_config_globalconfig: join(scratch, "global.npmrc") };

function run(command, args, cwd) {
  const result = spawnSync(command, args, { cwd, env, encoding: "utf8", maxBuffer: 16 * 1024 * 1024 });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(`${command} ${args.join(" ")} failed (${result.status}):\n${result.stderr || result.stdout}`);
  return result.stdout;
}

try {
  const output = JSON.parse(run("npm", ["pack", "--offline", "--json", "--ignore-scripts", "--pack-destination", scratch], root));
  const packed = Array.isArray(output) ? output : Object.values(output);
  assert.equal(packed.length, 1);
  const info = packed[0];
  assert.equal(info.name, manifest.name);
  assert.equal(info.version, manifest.version);
  assert.equal(info.filename, info.filename.split("/").pop());
  const tarball = join(scratch, info.filename);
  assert.equal(`sha512-${createHash("sha512").update(readFileSync(tarball)).digest("base64")}`, info.integrity);
  const paths = run("tar", ["-tzf", tarball], scratch).trim().split("\n").map((path) => {
    assert.match(path, /^package\//);
    return path.slice("package/".length);
  });
  assert.equal(new Set(paths).size, paths.length, "duplicate tarball entries");
  assert.deepEqual([...paths].sort(), info.files.map((file) => file.path).sort(), "tarball and npm pack file lists differ");
  const permitted = /^(?:package\.json|README\.md|LICENSE|wrangler\.jsonc|tsconfig\.json|cli\/(?:bin|node-check)\.mjs|cli\/lib\/[a-z0-9-]+\.mjs|src\/(?:[a-z0-9-]+\/)*[a-z0-9-]+\.ts|public\/(?:[a-z0-9-]+\/)*[a-z0-9-]+\.(?:html|js|css|svg|png|ico))$/;
  for (const path of paths) assert.match(path, permitted, `unexpected package file: ${path}`);
  for (const path of ["package.json", "README.md", "LICENSE", "wrangler.jsonc", "tsconfig.json", "src/index.ts", "cli/bin.mjs", "cli/node-check.mjs", "cli/lib/main.mjs", "cli/lib/project.mjs", "public/index.html", "public/app.js", "public/prefs.js", "public/style.css", "public/privacy.html", "public/favicon.ico"]) {
    assert.ok(paths.includes(path), `missing package file: ${path}`);
  }

  for (const asset of ["help.html", "help.css", "help.js"]) {
    assert.ok(paths.includes("public/" + asset), "missing help file: " + asset);
  }
  const installDir = join(scratch, "install");
  mkdirSync(installDir);
  writeFileSync(join(installDir, "package.json"), JSON.stringify({ name: "package-smoke", private: true, version: "1.0.0" }));
  run("npm", ["install", online ? "--prefer-offline" : "--offline", "--ignore-scripts", "--no-audit", "--no-fund", "--no-save", tarball], installDir);
  const installed = join(installDir, "node_modules", ...manifest.name.split("/"));
  const installedManifest = JSON.parse(readFileSync(join(installed, "package.json"), "utf8"));
  assert.equal(installedManifest.name, manifest.name);
  assert.equal(installedManifest.version, manifest.version);
  const bin = Object.entries(installedManifest.bin);
  assert.equal(bin.length, 1, "expected one installed binary");
  const [binName] = bin[0];
  assert.equal(run(process.execPath, [join(installDir, "node_modules", ".bin", binName), "--version"], installDir).trim(), manifest.version);
  const { loadProject } = await import(pathToFileURL(join(installed, "cli/lib/project.mjs")).href);
  const project = loadProject();
  assert.equal(realpathSync(project.dir), realpathSync(installed));
  assert.deepEqual(project.pkg, { name: manifest.name, version: manifest.version });
  assert.equal(project.workerName, loadProject(root).workerName);
  await build({
    absWorkingDir: installed, entryPoints: ["src/index.ts"], bundle: true, write: false, format: "esm",
    platform: "neutral", conditions: ["workerd", "worker", "browser"], mainFields: ["module", "main"],
    external: ["cloudflare:*", "node:*"], target: "es2022",
  });
  console.log(`Package smoke passed: ${manifest.name}@${manifest.version}, ${paths.length} files, installed CLI, project configuration and Worker bundle verified. ${info.integrity}`);
  if (process.argv.includes("--transport")) {
    const demo = spawnSync(process.execPath, ["scripts/demo.mjs", "--check"], {
      cwd: root, env: { ...env, POSTIE_TEST_PACKAGE: installed }, stdio: "inherit",
    });
    if (demo.error) throw demo.error;
    assert.equal(demo.status, 0, "Installed Worker failed its HTTP checks");
  }
  if (process.env.GITHUB_ACTIONS === "true" && process.env.GITHUB_OUTPUT) {
    appendFileSync(process.env.GITHUB_OUTPUT, `integrity=${info.integrity}\n`);
  }
} finally {
  rmSync(scratch, { recursive: true, force: true });
}
