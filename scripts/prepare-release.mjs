import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { pathToFileURL } from "node:url";
import { releaseChannel } from "./release-channel.mjs";

const manifests = [
  ["package.json", "postie-mcp"],
  ["package-lock.json", "postie-mcp"],
  ["server.json", "io.github.darkiceinteractive/postie-mcp"],
  ["plugins/postie-skills/.claude-plugin/plugin.json", "postie-skills"],
];

function stable(version) {
  releaseChannel({ name: "postie-mcp", version }, "v" + version, "false");
  const numbers = version.split(".").map(Number);
  if (!numbers.every(Number.isSafeInteger)) throw new Error("Version component too large");
  return numbers;
}

function compare(a, b) {
  const x = stable(a), y = stable(b);
  return x[0] - y[0] || x[1] - y[1] || x[2] - y[2];
}

// A prepared branch rehearses its own version. An unbumped branch defaults to the next patch.
export function candidate(current, requested, latest) {
  const parts = stable(current);
  if (latest !== undefined && compare(current, latest) < 0) throw new Error("Source is behind npm latest");
  const bump = requested || (latest !== undefined && current !== latest ? current : "patch");
  const index = ["major", "minor", "patch"].indexOf(bump);
  const next = index < 0 ? bump : parts.map((n, i) => i < index ? n : i === index ? n + 1 : 0).join(".");
  if (compare(next, current) < 0 || compare(next, latest ?? current) <= 0) {
    throw new Error("Expected a newer stable version");
  }
  return next;
}

export function plan(read, options) {
  const rows = manifests.map(([path, name]) => {
    const text = read(path);
    const json = JSON.parse(text);
    if (json.name !== name) throw new Error("Unexpected identity in " + path);
    return { path, text, json };
  });
  const current = rows[0].json.version;
  releaseChannel(rows[0].json, "v" + current, String(current?.includes("-alpha.")));
  for (const { path, json } of rows) {
    if (json.version !== current) throw new Error("Version mismatch in " + path);
    if (path === "package-lock.json" && (json.packages?.[""]?.version !== current || json.packages[""].name !== json.name)) {
      throw new Error("Lockfile root mismatch");
    }
  }
  if (!options) return { version: current };
  const version = candidate(current, options.requested, options.latest);
  const changes = new Map();
  for (const { path, text, json } of rows) {
    json.version = version;
    if (path === "package-lock.json") json.packages[""].version = version;
    // Preserve formatting and never rewrite a dependency that happens to have the same version.
    const updated = text.replace(/("version"\s*:\s*")[^"]+"/, '$1' + version + '"')
      .replace(/("packages"\s*:\s*{\s*""\s*:\s*{[^{}]*?"version"\s*:\s*")[^"]+"/, '$1' + version + '"');
    if (JSON.stringify(JSON.parse(updated)) !== JSON.stringify(json)) throw new Error("Unexpected manifest layout in " + path);
    changes.set(path, updated);
  }
  return { version, changes };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const [mode, ...extra] = process.argv.slice(2);
  if (!mode || extra.length) throw new Error("Use npm run release:prepare -- patch|minor|major|X.Y.Z");
  const options = mode === "--check" ? null : mode === "--rehearse"
    ? { requested: process.env.CANDIDATE_VERSION, latest: process.env.LATEST_VERSION ?? "" }
    : { requested: mode };
  const { version, changes } = plan(path => readFileSync(path, "utf8"), options);
  if (changes) {
    const paths = [...changes.keys(), "docs/tools.md", "public/help.html"];
    const originals = paths.map(path => [path, readFileSync(path)]);
    try {
      for (const [path, text] of changes) writeFileSync(path, text);
      execFileSync(process.execPath, ["scripts/help.mjs"], { stdio: "inherit" });
    } catch (error) {
      for (const [path, bytes] of originals) writeFileSync(path, bytes);
      throw error;
    }
  }
  console.log("Postie " + version + (changes ? " prepared. Review the diff and update CHANGELOG.md before release." : " manifests agree."));
}
