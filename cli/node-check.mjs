// The Node version gate and the list of JSON subcommands. bin.mjs and lib/main.mjs both use it.
// Loaded by bin.mjs before anything in lib/, so it must parse and run on old Node: no ?., ??, spread or top-level await.

// The bundled wrangler needs this Node version.
export const MIN_NODE = "22.12.0";

/** The subcommands that print one JSON object. `setup` is interactive and is not in this list. */
export const JSON_COMMANDS = ["check", "deploy", "google-steps", "microsoft-steps", "zoho-steps", "secrets", "verify", "doctor", "connect"];

/** True when `version` is at least `min` (default MIN_NODE). Compares major, minor and patch only; a pre-release suffix is ignored. */
export function nodeVersionOk(version, min) {
  var need = min || MIN_NODE;
  function parse(v) {
    return String(v).split(".").slice(0, 3).map(function (p) { return parseInt(p, 10) || 0; });
  }
  var a = parse(version);
  var b = parse(need);
  for (var i = 0; i < 3; i++) {
    var x = a[i] || 0;
    var y = b[i] || 0;
    if (x !== y) return x > y;
  }
  return true;
}

/** The error text shown when Node is too old. */
export function nodeVersionMessage(found) {
  return "Node.js " + MIN_NODE + " or newer is required, found " + found + ". Install a current Node.js (https://nodejs.org/)";
}

/**
 * The JSON command an argv names, or null (setup, no command, unknown command).
 * Tolerant on purpose: it is used on argv that failed to parse, to decide how to report that failure.
 */
export function jsonCommandOf(argv) {
  for (var i = 0; i < argv.length; i++) {
    var a = String(argv[i]);
    if (a === "--name" || a === "--url") {
      i++;
      continue;
    }
    if (a.charAt(0) === "-") continue;
    return JSON_COMMANDS.indexOf(a) !== -1 ? a : null;
  }
  return null;
}
