import { execFileSync } from "node:child_process";
import pkg from "../package.json" with { type: "json" };
import { verifyStableRelease } from "./stable-release.mjs";

const git = (...args) => execFileSync("git", args, { encoding: "utf8" }).trim();
verifyStableRelease(pkg, process.env, git);
