import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { stripJsonc } from "../lib/project.mjs";

const read = (file) => readFileSync(new URL(`../../${file}`, import.meta.url), "utf8");

test("a redeploy keeps variables set in the Cloudflare dashboard", () => {
  assert.equal(JSON.parse(stripJsonc(read("wrangler.jsonc"))).keep_vars, true);
});
