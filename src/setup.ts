import { fromB64, toB64 } from "./crypto";
import { hubStub, missingSecrets, type Env } from "./env";
import { HINT_MAX, HINT_RE } from "./google-link";
import { BASE_SCOPES, SCOPES } from "./tools";

export const MIN_SETUP_CODE = 12;

export type SetupState = "ready" | "open" | "off";

export interface StoredRow {
  salt: string;
  iv: string;
  ciphertext: string;
}

export interface SetupConfig {
  ownerEmails: string;
  googleClientId: string;
  googleClientSecret: string;
  tokenKey?: string;
}

export interface SetupInput {
  code: string;
  ownerEmail: string;
  clientId: string;
  clientSecret: string;
}

export type SetupResult = { ok: true } | { error: string; status: number };

export const SETUP_SCOPES = { required: ["openid", "email", ...BASE_SCOPES], optional: [SCOPES.settings] };

const enc = new TextEncoder();
const CLIENT_ID_RE = /^[0-9]+-[a-z0-9]+\.apps\.googleusercontent\.com$/;
const CLIENT_SECRET_RE = /^[\x21-\x7e]{10,200}$/;
const OWNER_LIST_MAX = 2000;

// The example value this project once published, and codes with almost no variety, are refused.
const PUBLISHED_CODES = new Set(["choose-a-long-passphrase"]);
const MIN_DISTINCT_CHARS = 5;

export const setupCodeUsable = (env: Env) =>
  typeof env.SETUP_CODE === "string" &&
  env.SETUP_CODE.length >= MIN_SETUP_CODE &&
  !PUBLISHED_CODES.has(env.SETUP_CODE.trim().toLowerCase()) &&
  new Set(env.SETUP_CODE).size >= MIN_DISTINCT_CHARS;

export function setupState(env: Env): SetupState {
  if (!missingSecrets(env).length) return "ready";
  return setupCodeUsable(env) ? "open" : "off";
}

const SECOND_LEVEL = new Set(["co", "com", "org", "net", "gov", "edu", "ac"]);

// Same rule as registrableDomain in cli/lib/google.mjs.
export function registrableDomain(origin: string): string {
  const host = new URL(origin).hostname;
  const labels = host.split(".");
  if (labels.length <= 2 || /^[\d.]+$/.test(host) || host.startsWith("[")) return host;
  if (host.endsWith(".workers.dev")) return labels.slice(-3).join(".");
  const tld = labels[labels.length - 1];
  const take = tld.length === 2 && SECOND_LEVEL.has(labels[labels.length - 2]) ? 3 : 2;
  return labels.slice(-take).join(".");
}

async function configKey(code: string, salt: Uint8Array, usage: "encrypt" | "decrypt"): Promise<CryptoKey> {
  const base = await crypto.subtle.importKey("raw", enc.encode(code), "HKDF", false, ["deriveKey"]);
  return crypto.subtle.deriveKey(
    { name: "HKDF", hash: "SHA-256", salt, info: enc.encode("config-v1") },
    base,
    { name: "AES-GCM", length: 256 },
    false,
    [usage],
  );
}

export async function encryptConfig(code: string, cfg: SetupConfig): Promise<StoredRow> {
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const key = await configKey(code, salt, "encrypt");
  const ct = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, enc.encode(JSON.stringify(cfg)));
  return { salt: toB64(salt), iv: toB64(iv), ciphertext: toB64(new Uint8Array(ct)) };
}

// Any failure (wrong code, damaged row) means "no stored config".
export async function decryptConfig(code: string, row: StoredRow): Promise<SetupConfig | null> {
  try {
    const key = await configKey(code, fromB64(row.salt), "decrypt");
    const pt = await crypto.subtle.decrypt({ name: "AES-GCM", iv: fromB64(row.iv) }, key, fromB64(row.ciphertext));
    const cfg = JSON.parse(new TextDecoder().decode(pt)) as Record<string, unknown>;
    const str = (v: unknown) => typeof v === "string" && v.length > 0;
    if (!str(cfg.ownerEmails) || !str(cfg.googleClientId) || !str(cfg.googleClientSecret)) return null;
    if (cfg.tokenKey !== undefined && !str(cfg.tokenKey)) return null;
    return cfg as unknown as SetupConfig;
  } catch {
    return null;
  }
}

// Env wins per value.
export function applyConfig(env: Env, cfg: SetupConfig): Env {
  return {
    ...env,
    OWNER_EMAILS: env.OWNER_EMAILS || cfg.ownerEmails,
    GOOGLE_CLIENT_ID: env.GOOGLE_CLIENT_ID || cfg.googleClientId,
    GOOGLE_CLIENT_SECRET: env.GOOGLE_CLIENT_SECRET || cfg.googleClientSecret,
    TOKEN_KEY: env.TOKEN_KEY || cfg.tokenKey,
  };
}

export interface ConfigCache {
  code: string;
  iv: string;
  cfg: SetupConfig;
}

// Shared by the Worker and the Hub. Returns the effective env and the cache to keep (only a complete result is cached).
export async function resolveFromRow(env: Env, row: StoredRow | null, cache: ConfigCache | null): Promise<{ env: Env; cache: ConfigCache | null }> {
  const code = env.SETUP_CODE;
  if (!code || !row) return { env, cache };
  if (cache && cache.code === code && cache.iv === row.iv) return { env: applyConfig(env, cache.cfg), cache };
  const cfg = await decryptConfig(code, row);
  if (!cfg) return { env, cache: null };
  const out = applyConfig(env, cfg);
  return { env: out, cache: missingSecrets(out).length ? null : { code, iv: row.iv, cfg } };
}

let workerCache: ConfigCache | null = null;
let workerCacheAt = 0;
// A complete config is reused without asking the Hub for this long, so most requests cost no extra call.
const WORKER_CACHE_MS = 60_000;

export async function resolveEnv(env: Env): Promise<Env> {
  if (!missingSecrets(env).length || !env.SETUP_CODE) return env;
  if (workerCache && workerCache.code === env.SETUP_CODE && Date.now() - workerCacheAt < WORKER_CACHE_MS) return applyConfig(env, workerCache.cfg);
  const row = await hubStub(env).setupRow();
  const resolved = await resolveFromRow(env, row, workerCache);
  workerCache = resolved.cache;
  workerCacheAt = Date.now();
  return resolved.env;
}

export function forgetWorkerConfig(): void {
  workerCache = null;
}

// Compares digests so the time taken does not depend on where the inputs differ.
export async function sameSecret(given: string, expected: string): Promise<boolean> {
  const [a, b] = await Promise.all([given, expected].map((s) => crypto.subtle.digest("SHA-256", enc.encode(s))));
  const x = new Uint8Array(a);
  const y = new Uint8Array(b);
  let diff = 0;
  for (let i = 0; i < x.length; i++) diff |= x[i] ^ y[i];
  return diff === 0;
}

export function validateSetup(input: SetupInput): { cfg: Omit<SetupConfig, "tokenKey"> } | { error: string } {
  const owners = input.ownerEmail.length <= OWNER_LIST_MAX ? input.ownerEmail.split(",").map((e) => e.trim().toLowerCase()).filter(Boolean) : [];
  if (!owners.length || owners.some((e) => e.length > HINT_MAX || !HINT_RE.test(e))) return { error: "bad_owner_email" };
  const clientId = input.clientId.trim();
  if (!CLIENT_ID_RE.test(clientId)) return { error: "bad_client_id" };
  const clientSecret = input.clientSecret.trim();
  if (!CLIENT_SECRET_RE.test(clientSecret)) return { error: "bad_client_secret" };
  return { cfg: { ownerEmails: owners.join(","), googleClientId: clientId, googleClientSecret: clientSecret } };
}
