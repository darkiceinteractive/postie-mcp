import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

test("standalone workerd binds every Env setting to the matching environment variable", () => {
  const source = readFileSync(new URL("../../src/env.ts", import.meta.url), "utf8");
  const config = readFileSync(new URL("../../workerd.capnp", import.meta.url), "utf8").replace(/#.*$/gm, "");
  const fields = /export interface Env\s*\{([^}]*)\}/.exec(source)[1];
  const internal = new Set([
    "HUB", // Durable Object namespace
    "OAUTH_KV", "ASSETS", // adapted from KV_STORE and DISK_ASSETS by selfhost/entry.js
    "OAUTH_PROVIDER", // provided by the OAuth library
  ]);
  const settings = [...fields.matchAll(/^\s*(\w+)\??\s*:/gm)].map(m => m[1]).filter(name => !internal.has(name));
  const bindings = [...config.matchAll(/\(\s*name\s*=\s*"(\w+)"\s*,\s*fromEnvironment\s*=\s*"(\w+)"\s*\)/g)];
  assert.deepEqual(bindings.map(m => [m[1], m[2]]).sort(), settings.sort().map(name => [name, name]));
});
