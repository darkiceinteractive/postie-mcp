import { verifyStableRelease } from "./stable-release.mjs";

// GitHub supplies the prerelease flag to the workflow environment as a string.
export function releaseChannel(pkg, tag, prerelease) {
  if (pkg.name !== "postie-mcp" || typeof pkg.version !== "string" || tag !== "v" + pkg.version) {
    throw new Error("Release tag or package identity mismatch");
  }
  const version = /^(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)(-alpha\.(?:0|[1-9]\d*))?$/;
  const match = version.exec(pkg.version);
  if (match && match[1] && prerelease === "true") return "alpha";
  if (match && !match[1] && prerelease === "false") return "stable";
  throw new Error("Expected a stable release or a numbered alpha marked as a GitHub prerelease");
}

export function verifiedChannel(pkg, env, git) {
  const channel = releaseChannel(pkg, env.TAG, env.PRERELEASE);
  if (channel === "stable") {
    verifyStableRelease(pkg, env, git);
    return channel;
  }
  const commit = ref => git("rev-parse", "--verify", "--end-of-options", ref + "^{commit}");
  const head = commit("HEAD");
  if (!/^[0-9a-f]{40}$/.test(head) || env.GITHUB_SHA !== head ||
      env.GITHUB_REF !== "refs/tags/" + env.TAG || commit(env.GITHUB_REF) !== head) {
    throw new Error("The checked-out commit, release event and tag must agree");
  }
  if (env.TAG !== "v0.3.0-alpha.1" || env.POSTIE_ALPHA_1_SHA !== head ||
      commit("refs/remotes/origin/release/0.3.0-alpha.1") !== head) {
    throw new Error("The alpha must match the approved commit and the release branch tip");
  }
  return channel;
}
