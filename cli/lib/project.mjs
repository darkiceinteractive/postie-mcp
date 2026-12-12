// Finds the package folder, the Worker name and the wrangler command to run. It only reads files and starts nothing.
import { readFileSync, existsSync } from "node:fs";
import { createRequire } from "node:module";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { validWorkerName } from "./validate.mjs";

/** Remove // and block comments and trailing commas without touching string contents. */
export function stripJsonc(text) {
  let out = "";
  let i = 0;
  while (i < text.length) {
    const c = text[i];
    if (c === '"') {
      let j = i + 1;
      while (j < text.length && text[j] !== '"') j += text[j] === "\\" ? 2 : 1;
      out += text.slice(i, j + 1);
      i = j + 1;
    } else if (c === "/" && text[i + 1] === "/") {
      while (i < text.length && text[i] !== "\n") i++;
    } else if (c === "/" && text[i + 1] === "*") {
      const end = text.indexOf("*/", i + 2);
      i = end === -1 ? text.length : end + 2;
    } else {
      out += c;
      i++;
    }
  }
  return out.replace(/,(\s*[}\]])/g, "$1");
}

/** The `name` in wrangler.jsonc text, or null if it is missing or the text cannot be parsed. */
export function parseWorkerName(jsoncText) {
  try {
    const name = JSON.parse(stripJsonc(jsoncText)).name;
    return typeof name === "string" && name ? name : null;
  } catch {
    return null;
  }
}

/** The package root is the parent of cli/, wherever the package is installed. */
export function loadProject(dir = resolve(dirname(fileURLToPath(import.meta.url)), "..", "..")) {
  const pkg = JSON.parse(readFileSync(join(dir, "package.json"), "utf8"));
  const configPath = ["wrangler.jsonc", "wrangler.json"].map((f) => join(dir, f)).find((p) => existsSync(p));
  const configName = configPath ? parseWorkerName(readFileSync(configPath, "utf8")) : null;
  const workerName = [configName, pkg.name].find(validWorkerName);
  if (!workerName) {
    throw new Error("Could not find a usable Worker name: set \"name\" in wrangler.jsonc to letters, digits, hyphens or underscores (not starting with a hyphen), or pass --name");
  }
  return { dir, pkg: { name: pkg.name, version: pkg.version }, workerName };
}

const defaultResolvePkg = () => createRequire(import.meta.url).resolve("wrangler/package.json");

/** Wrangler from this package's own node_modules, run with the current node; npx as the fallback. */
export function resolveWranglerCmd(resolvePkg = defaultResolvePkg) {
  try {
    const pkgPath = resolvePkg();
    const bin = JSON.parse(readFileSync(pkgPath, "utf8")).bin;
    const rel = typeof bin === "string" ? bin : bin?.wrangler;
    if (rel) return [process.execPath, join(dirname(pkgPath), rel)];
  } catch {
    // not resolvable: fall through to npx
  }
  return ["npx", "wrangler"];
}
