const enc = new TextEncoder();
const dec = new TextDecoder();

export function toB64(bytes: Uint8Array): string {
  let s = "";
  for (const b of bytes) s += String.fromCharCode(b);
  return btoa(s);
}

export function fromB64(text: string): Uint8Array {
  const s = atob(text.replace(/-/g, "+").replace(/_/g, "/"));
  const out = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i);
  return out;
}

export function toB64Url(bytes: Uint8Array): string {
  return toB64(bytes).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

export function randomToken(bytes = 24): string {
  return toB64Url(crypto.getRandomValues(new Uint8Array(bytes)));
}

function keyBytes(tokenKey: string | undefined): Uint8Array {
  if (!tokenKey) throw new Error("TOKEN_KEY is not set");
  const bytes = fromB64(tokenKey.trim());
  if (bytes.length !== 32) throw new Error("TOKEN_KEY must be base64 of exactly 32 bytes");
  return bytes;
}

export const KEY_VERSION = 1;

export interface Sealed {
  ciphertext: string;
  iv: string;
  keyVersion: number;
}

export async function encryptToken(tokenKey: string | undefined, plaintext: string, sub: string): Promise<Sealed> {
  const key = await crypto.subtle.importKey("raw", keyBytes(tokenKey), "AES-GCM", false, ["encrypt"]);
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const ct = await crypto.subtle.encrypt({ name: "AES-GCM", iv, additionalData: enc.encode(sub) }, key, enc.encode(plaintext));
  return { ciphertext: toB64(new Uint8Array(ct)), iv: toB64(iv), keyVersion: KEY_VERSION };
}

export async function decryptToken(tokenKey: string | undefined, sealed: Sealed, sub: string): Promise<string> {
  const key = await crypto.subtle.importKey("raw", keyBytes(tokenKey), "AES-GCM", false, ["decrypt"]);
  const pt = await crypto.subtle.decrypt(
    { name: "AES-GCM", iv: fromB64(sealed.iv), additionalData: enc.encode(sub) },
    key,
    fromB64(sealed.ciphertext),
  );
  return dec.decode(pt);
}

async function hmacKey(tokenKey: string | undefined): Promise<CryptoKey> {
  const base = await crypto.subtle.importKey("raw", keyBytes(tokenKey), "HKDF", false, ["deriveKey"]);
  return crypto.subtle.deriveKey(
    { name: "HKDF", hash: "SHA-256", salt: new Uint8Array(0), info: enc.encode("gmail-accounts session v1") },
    base,
    { name: "HMAC", hash: "SHA-256", length: 256 },
    false,
    ["sign", "verify"],
  );
}

export async function signValue(tokenKey: string | undefined, value: string): Promise<string> {
  const sig = await crypto.subtle.sign("HMAC", await hmacKey(tokenKey), enc.encode(value));
  return `${value}.${toB64Url(new Uint8Array(sig))}`;
}

export async function verifySigned(tokenKey: string | undefined, signed: string): Promise<string | null> {
  const i = signed.lastIndexOf(".");
  if (i < 1) return null;
  const value = signed.slice(0, i);
  try {
    const ok = await crypto.subtle.verify("HMAC", await hmacKey(tokenKey), fromB64(signed.slice(i + 1)), enc.encode(value));
    return ok ? value : null;
  } catch {
    return null;
  }
}
