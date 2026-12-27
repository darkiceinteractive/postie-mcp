// Returns the path to forward to the disk service, or null when it must be refused.
export function safeAssetPath(pathname) {
  let decoded;
  try {
    decoded = decodeURIComponent(pathname);
  } catch {
    return null;
  }
  if (decoded.includes("..") || decoded.includes("\\") || decoded.includes("\0")) return null;
  // A sequence still encoded after one decode means the path was double-encoded; a downstream decode could turn it into traversal.
  if (/%[0-9a-fA-F]{2}/.test(decoded)) return null;
  return pathname;
}

// The origin of PUBLIC_URL, or null when it is not a full http or https address.
export function publicOrigin(value) {
  if (!URL.canParse(value)) return null;
  const { protocol, origin } = new URL(value);
  return protocol === "http:" || protocol === "https:" ? origin : null;
}
