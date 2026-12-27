// Input checks, secret handling and redaction for the installer. Every secret passes through here.
// A ValidationError never contains the bad value, and redact() runs before any text is clipped or printed.
import { randomBytes } from "node:crypto";

/** The Worker secrets the installer manages. */
export const SECRET_NAMES = ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS", "TOKEN_KEY"];
/** Secrets a person must supply on first setup. */
export const REQUIRED_FROM_USER = ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "OWNER_EMAILS"];
/** Secrets the installer creates itself when they are not set. */
export const GENERATED = ["TOKEN_KEY"];

/** Thrown for bad user input. The message never contains the offending value. */
export class ValidationError extends Error {}

const LOCAL_HOSTS = new Set(["localhost", "127.0.0.1", "[::1]"]);

/** Returns the origin of an https URL (http only for localhost). Throws ValidationError for a path, query, fragment, credentials or odd characters. */
export function normUrl(input) {
  const raw = String(input ?? "").trim();
  const msg = "url must be an https origin such as https://name.account.workers.dev (http only for localhost), with no path, query, fragment or credentials";
  if (!/^https?:\/\/[^/?#\s]+\/?$/.test(raw) || /[^\x21-\x7e]/.test(raw)) throw new ValidationError(msg);
  let url;
  try {
    url = new URL(raw);
  } catch {
    throw new ValidationError(msg);
  }
  if (url.username || url.password || url.pathname !== "/" || url.search || url.hash) throw new ValidationError(msg);
  if (url.protocol === "http:" && !LOCAL_HOSTS.has(url.hostname)) throw new ValidationError(msg);
  if (url.protocol !== "http:" && url.protocol !== "https:") throw new ValidationError(msg);
  // Shell metacharacters such as & can survive URL parsing in a hostname; keep them out of every later command line.
  if (!LOCAL_HOSTS.has(url.hostname) && !/^[a-z0-9.-]+$/.test(url.hostname)) throw new ValidationError(msg);
  return url.origin;
}

/** Rejects line breaks, control and other non-printable characters in a secret. A plain space is allowed. */
export function assertPrintable(name, value) {
  for (const ch of value) {
    if (ch !== " " && /[\p{C}\p{Z}]/u.test(ch)) {
      throw new ValidationError(`${name} contains a line break, control or non-printable character, which is not allowed in a secret value`);
    }
  }
}

/** Lowercases, de-duplicates and re-joins a comma-separated list. Throws unless every entry looks like an address. */
export function normOwnerEmails(value) {
  const emails = value.split(",").map((e) => e.trim().toLowerCase()).filter(Boolean);
  if (!emails.length || !emails.every((e) => /^[^\s@,]+@[^\s@,]+\.[^\s@,]+$/.test(e))) {
    throw new ValidationError("OWNER_EMAILS must be one or more comma-separated email addresses");
  }
  return [...new Set(emails)].join(",");
}

/** Accepts only canonical base64 that decodes to exactly 32 bytes. */
export function checkTokenKey(value) {
  const ok = /^[A-Za-z0-9+/]+={0,2}$/.test(value) && Buffer.from(value, "base64").length === 32 &&
    Buffer.from(value, "base64").toString("base64") === value;
  if (!ok) throw new ValidationError("TOKEN_KEY must be base64 that decodes to exactly 32 bytes");
  return value;
}

/** Validates one secret by name and returns the value to store (owner addresses are normalised). */
export function validateValue(name, value) {
  assertPrintable(name, value);
  if (name === "OWNER_EMAILS") return normOwnerEmails(value);
  if (name === "TOKEN_KEY") return checkTokenKey(value);
  if (!value.trim()) throw new ValidationError(`${name} is empty`);
  return value;
}

/** A new random 32-byte key as base64, the shape checkTokenKey accepts. */
export function genKey() {
  return randomBytes(32).toString("base64");
}

/** Values from the environment, then a JSON object on stdin (stdin wins). All validated. */
const TRIMMED = new Set(["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET"]);
const tidy = (n, v) => (TRIMMED.has(n) ? v.trim() : v);

/** A copy of the environment for child processes, without the secret inputs. */
export function scrubEnv(env) {
  const out = { ...env };
  for (const n of SECRET_NAMES) delete out[n];
  return out;
}

/** Every non-empty secret-looking value in env and stdin JSON, unvalidated, for redaction on error paths. */
export function collectSecretValues(env, stdinText) {
  const out = new Set();
  const add = (v) => {
    if (typeof v === "string" && v) {
      out.add(v);
      if (v.trim()) out.add(v.trim());
    }
  };
  for (const n of SECRET_NAMES) add(env?.[n]);
  try {
    const data = JSON.parse(stdinText || "null");
    if (data && typeof data === "object") for (const n of SECRET_NAMES) add(data[n]);
  } catch {
    // not JSON: nothing to collect
  }
  return [...out];
}

/** Secrets from the environment, then from a JSON object on stdin (stdin wins), validated. Throws ValidationError on bad stdin or values. */
export function readInputs(env, stdinText) {
  const raw = {};
  for (const n of SECRET_NAMES) if (typeof env?.[n] === "string" && env[n]) raw[n] = tidy(n, env[n]);
  if (stdinText && stdinText.trim()) {
    let data;
    try {
      data = JSON.parse(stdinText);
    } catch {
      throw new ValidationError('stdin must be a JSON object such as {"GOOGLE_CLIENT_SECRET": "..."}');
    }
    if (!data || typeof data !== "object" || Array.isArray(data)) throw new ValidationError("stdin must be a JSON object");
    for (const n of SECRET_NAMES) {
      if (data[n] === undefined || data[n] === null || data[n] === "") continue;
      if (typeof data[n] !== "string") throw new ValidationError(`${n} must be a string`);
      raw[n] = tidy(n, data[n]);
    }
  }
  const out = {};
  for (const [n, v] of Object.entries(raw)) out[n] = validateValue(n, v);
  return out;
}

/** Replace known secret values. Always redact before truncating, or a cut value could slip through. */
export function redact(text, values = []) {
  const src = String(text ?? "");
  const list = [...new Set(values.filter((v) => typeof v === "string" && v))];
  // Find every occurrence of every value, overlaps included, then merge overlapping spans so no suffix of one value survives.
  const spans = [];
  for (const v of list) {
    for (let i = src.indexOf(v); i !== -1; i = src.indexOf(v, i + 1)) spans.push([i, i + v.length]);
  }
  if (!spans.length) return src;
  spans.sort((a, b) => a[0] - b[0] || b[1] - a[1]);
  let out = "";
  let pos = 0;
  let [start, end] = spans[0];
  const flush = () => {
    out += src.slice(pos, start) + "[redacted]";
    pos = end;
  };
  for (const [s, e] of spans.slice(1)) {
    if (s < end) end = Math.max(end, e);
    else {
      flush();
      [start, end] = [s, e];
    }
  }
  flush();
  return out + src.slice(pos);
}

/** Redacts, then keeps about the last `n` characters, for error text in a result. It never starts inside a line, so a long line is kept whole. */
export function clip(text, values, n = 300) {
  const clean = redact(text, values).trim();
  return clean.length <= n ? clean : clean.slice(clean.lastIndexOf("\n", clean.length - n) + 1);
}

/** True for a Worker name wrangler accepts here: letters, digits, hyphens and underscores, not starting with a hyphen. */
export function validWorkerName(name) {
  return typeof name === "string" && /^[A-Za-z0-9_][A-Za-z0-9_-]{0,62}$/.test(name);
}
