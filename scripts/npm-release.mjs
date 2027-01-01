// The last two jobs of the release workflow. `publish` packs this commit, compares it with the package that was tested and publishes it.
// `confirm` waits until npm gives that package out and runs it. Both can be run again: a version that npm already has must be the same package.
import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, readFileSync, realpathSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { setTimeout as sleep } from "node:timers/promises";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";

const TAGS = { stable: "latest", alpha: "alpha" };

async function run(command, args, { cwd, env }) {
  const { stdout, stderr } = await promisify(execFile)(command, args, { cwd, env });
  process.stderr.write(stderr);
  return stdout.trim();
}

export const pack = (at) => run("npm", ["pack", "--ignore-scripts", "--offline", "--silent"], at);
export const integrityOf = (archive, cwd) => `sha512-${createHash("sha512").update(readFileSync(join(cwd, archive))).digest("base64")}`;

function target({ cwd, channel }) {
  const tag = Object.hasOwn(TAGS, channel ?? "") ? TAGS[channel] : undefined;
  if (!tag) throw new Error(`Unknown channel "${channel}"`);
  const { name, version } = JSON.parse(readFileSync(join(cwd, "package.json"), "utf8"));
  return { name, version, tag };
}

/** What npm gives out: to an installer, which can be a copy of up to 5 minutes old, or with `fresh` what the registry itself holds. */
async function onNpm({ env, expected }, { name, version, tag }, fresh = false) {
  const url = `${(env.npm_config_registry ?? "https://registry.npmjs.org").replace(/\/$/, "")}/${name}${fresh ? "?write=true" : ""}`;
  const res = await fetch(url, { headers: { accept: "application/vnd.npm.install-v1+json" }, signal: AbortSignal.timeout(30_000) });
  if (!res.ok && res.status !== 404) throw new Error(`npm answered ${res.status} for ${name}`);
  const doc = res.ok ? await res.json() : {};
  const found = doc.versions?.[version];
  if (found && found.dist.integrity !== expected) {
    throw Object.assign(new Error(`npm already has a different ${version}: ${found.dist.integrity}, not ${expected}`), { final: true });
  }
  return { has: !!found, tagged: doc["dist-tags"]?.[tag] };
}

const isNewer = (a, b) => a.localeCompare(b, "en", { numeric: true }) > 0;

// npm can take a package and lose the answer, or hold it back while it is scanned and refuse the same version until then.
const UNSURE = /code (E(CONN|TIMEDOUT|5\d\d|409)|FETCH_ERROR)|previously published/;

export async function publish(release) {
  const to = target(release);
  const archive = await pack(release);
  const actual = integrityOf(archive, release.cwd);
  if (actual !== release.expected) throw new Error(`This is not the package that was tested: ${actual}, not ${release.expected}`);

  const before = await onNpm(release, to, true);
  if (before.has) return "already there";
  if (to.tag === "latest" && before.tagged && !isNewer(to.version, before.tagged)) {
    throw new Error(`npm's latest is ${before.tagged}, and ${to.version} would take it back`);
  }
  try {
    console.log(await run("npm", ["publish", `./${archive}`, "--ignore-scripts", "--access", "public", "--tag", to.tag], release));
  } catch (error) {
    if (!(await onNpm(release, to, true)).has) {
      if (!UNSURE.test(error.stderr)) throw error;
      return "npm may have it, and confirm will tell";
    }
  }
  return "published";
}

/** npm usually gives a package out within 5 minutes, and can take more than 15. */
export async function confirm(release, { tries = 360, wait = 5_000 } = {}) {
  const to = target(release);
  const at = { ...release, cwd: mkdtempSync(join(tmpdir(), "postie-confirm-")) };
  try {
    for (let left = tries - 1; ; left--) {
      try {
        const now = await onNpm(release, to);
        if (!now.has) throw new Error(`npm does not have ${to.version} yet. To try again, choose Re-run all jobs`);
        // A later release can have moved the tag on, which is no fault of this one.
        if (now.tagged !== to.version && !isNewer(now.tagged ?? "", to.version)) throw new Error(`npm's ${to.tag} is ${now.tagged}, not ${to.version}`);
        await run("npm", ["install", "--prefer-online", "--no-audit", "--no-fund", `${to.name}@${to.version}`], at);
        break;
      } catch (error) {
        if (error.final || left <= 0) throw error;
        await sleep(wait);
      }
    }
    const answer = await run(join(at.cwd, "node_modules", ".bin", to.name), ["--version"], at);
    if (answer !== to.version) throw new Error(`The published package answered "${answer}", not "${to.version}"`);
  } finally {
    rmSync(at.cwd, { recursive: true, force: true });
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(realpathSync(process.argv[1])).href) {
  const steps = { publish, confirm };
  const step = Object.hasOwn(steps, process.argv[2] ?? "") ? process.argv[2] : undefined;
  if (!step) throw new Error("Use publish or confirm");
  const result = await steps[step]({ cwd: process.cwd(), env: process.env, expected: process.env.EXPECTED, channel: process.env.CHANNEL });
  console.log(`${step}: ${result ?? "npm gives out the tested package, and it runs"}`);
}
