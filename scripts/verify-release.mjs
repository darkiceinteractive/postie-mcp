import { execFileSync } from "node:child_process";
import pkg from "../package.json" with { type: "json" };
import { verifiedChannel } from "./release-channel.mjs";

const git = (...args) => execFileSync("git", args, { encoding: "utf8" }).trim();
console.log(verifiedChannel(pkg, process.env, git));
