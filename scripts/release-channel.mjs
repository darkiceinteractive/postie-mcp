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
