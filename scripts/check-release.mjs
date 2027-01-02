import { spawnSync } from "node:child_process";
import { findChrome } from "../test/ui/cdp.mjs";

if (!findChrome()) throw new Error("Release checks require Chrome or Chromium. Set CHROME_PATH to its executable.");

for (const args of [["check:version"], ["check:help"], ["check"], ["build:selfhost"], ["test:package", "--", "--transport"]]) {
  const run = spawnSync(process.execPath, [process.env.npm_execpath, "run", ...args], { stdio: "inherit" });
  if (run.error) throw run.error;
  if (run.status !== 0) process.exit(run.status ?? 1);
}
