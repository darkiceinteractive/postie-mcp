import { toB64, toB64Url } from "./crypto";

export class MimeError extends Error {}

export interface MessageFields {
  from?: string;
  to?: string[];
  cc?: string[];
  bcc?: string[];
  subject?: string;
  inReplyTo?: string;
  references?: string;
  body: string;
}

export const ALLOWED_HEADERS = [
  "From",
  "To",
  "Cc",
  "Bcc",
  "Subject",
  "In-Reply-To",
  "References",
  "MIME-Version",
  "Content-Type",
  "Content-Transfer-Encoding",
] as const;

const enc = new TextEncoder();

function checkValue(name: string, value: string): string {
  if (/[\x00-\x1f\x7f]/.test(value)) throw new MimeError(`${name} contains a control character`);
  return value;
}

const isAscii = (s: string) => /^[\x20-\x7e]*$/.test(s);

function encodedWords(text: string): string {
  const words: string[] = [];
  let current = "";
  for (const ch of text) {
    const next = current + ch;
    if (enc.encode(next).length > 36) {
      words.push(current);
      current = ch;
    } else current = next;
  }
  if (current) words.push(current);
  return words.map((w) => `=?UTF-8?B?${toB64(enc.encode(w))}?=`).join("\r\n ");
}

function encodeAddress(raw: string): string {
  const value = checkValue("address", raw).trim();
  if (!value) throw new MimeError("empty address");
  const m = /^(.*?)\s*<([^<>]+)>$/.exec(value);
  if (!m) {
    if (!isAscii(value) || !/^[^@\s,<>"[\]]+@[^@\s,<>"[\]]+$/.test(value)) throw new MimeError(`invalid address: ${value}`);
    return value;
  }
  const name = m[1].replace(/^"|"$/g, "");
  const addr = m[2].trim();
  if (!isAscii(addr) || /[\s,]/.test(addr)) throw new MimeError(`invalid address: ${addr}`);
  if (!name) return addr;
  if (/^(=\?[^?\s]+\?[BbQq]\?[^?\s]*\?=\s*)+$/.test(name)) return `${name} <${addr}>`;
  if (!isAscii(name)) return `${encodedWords(name)} <${addr}>`;
  return `"${name.replace(/(["\\])/g, "\\$1")}" <${addr}>`;
}

function addressList(name: string, list: string[] | undefined): string | null {
  if (!list || list.length === 0) return null;
  return `${name}: ${list.map(encodeAddress).join(", ")}`;
}

function wrap76(b64: string): string {
  return b64.replace(/(.{76})/g, "$1\r\n").replace(/\r\n$/, "");
}

export function buildMessage(f: MessageFields): string {
  const lines: (string | null)[] = [];
  if (f.from) lines.push(`From: ${encodeAddress(f.from)}`);
  lines.push(addressList("To", f.to), addressList("Cc", f.cc), addressList("Bcc", f.bcc));
  if (f.subject !== undefined) {
    const subject = checkValue("Subject", f.subject);
    lines.push(`Subject: ${isAscii(subject) ? subject : encodedWords(subject)}`);
  }
  if (f.inReplyTo) lines.push(`In-Reply-To: ${checkValue("In-Reply-To", f.inReplyTo)}`);
  if (f.references) lines.push(`References: ${checkValue("References", f.references)}`);
  lines.push(
    "MIME-Version: 1.0",
    "Content-Type: text/plain; charset=UTF-8",
    "Content-Transfer-Encoding: base64",
  );
  const body = f.body.replace(/\r\n|\r|\n/g, "\r\n");
  const header = lines.filter((l): l is string => l !== null).join("\r\n");
  return `${header}\r\n\r\n${wrap76(toB64(enc.encode(body)))}\r\n`;
}

export function toRaw(message: string): string {
  return toB64Url(enc.encode(message));
}
