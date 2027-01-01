export function verifyStableRelease(pkg, env, git) {
  if (env.GITHUB_REPOSITORY !== "darkiceinteractive/postie-mcp" ||
      !env.POSTIE_RELEASE_OWNER_ID || env.GITHUB_ACTOR_ID !== env.POSTIE_RELEASE_OWNER_ID ||
      !env.GITHUB_ACTOR || env.GITHUB_TRIGGERING_ACTOR !== env.GITHUB_ACTOR) {
    throw new Error("Only the configured owner can publish this release");
  }
  const stable = /^(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)$/;
  if (pkg.name !== "postie-mcp" || typeof pkg.version !== "string" || !stable.test(pkg.version) ||
      env.PRERELEASE !== "false" || env.TAG !== "v" + pkg.version) {
    throw new Error("Expected a stable Postie release matching package.json");
  }
  const commit = ref => git("rev-parse", "--verify", "--end-of-options", ref + "^{commit}");
  const head = commit("HEAD");
  if (!/^[0-9a-f]{40}$/.test(head) || env.GITHUB_SHA !== head ||
      env.GITHUB_REF !== "refs/tags/" + env.TAG || commit(env.GITHUB_REF) !== head) {
    throw new Error("The checked-out commit, event and tag must agree");
  }
  git("merge-base", "--is-ancestor", head, "refs/remotes/origin/main");
}
