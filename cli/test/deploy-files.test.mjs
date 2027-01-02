import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { stripJsonc } from "../lib/project.mjs";

const read = (file) => readFileSync(new URL(`../../${file}`, import.meta.url), "utf8");

test("a redeploy keeps variables set in the Cloudflare dashboard", () => {
  assert.equal(JSON.parse(stripJsonc(read("wrangler.jsonc"))).keep_vars, true);
});

// npm installs only the workerd package matching the build machine, so the image must not name one of them.
test("the Dockerfile takes the workerd binary of whichever Linux machine builds it", () => {
  const packages = Object.keys(JSON.parse(read("package-lock.json")).packages).filter((k) => k.startsWith("node_modules/@cloudflare/workerd-linux-"));
  assert.ok(packages.length > 1);
  const dockerfile = read("Dockerfile");
  const [, source, fixed] = /^RUN cp (\S+)\/bin\/workerd (\S+)\r?$/m.exec(dockerfile) ?? [];
  const pattern = new RegExp(`^${source?.replace("*", "[^/]*")}$`);
  for (const name of packages) assert.match(name, pattern);
  assert.ok(dockerfile.includes(`COPY --from=build ${fixed} /usr/local/bin/workerd`));
});
