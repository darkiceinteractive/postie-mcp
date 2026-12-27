// Builds the raw RFC 5322 message that Gmail drafts are created from. Outlook drafts do not use this file.
// Only the headers in ALLOWED_HEADERS are written: no X- headers and no generator names.
// Every header value is checked for control characters, so CR or LF can never start a new header.
// Bodies are base64, so body text cannot add a header either.

import { toB64, toB64Url } from "./crypto";

/** Thrown for an invalid or over-long address, or a header value with a control character. The message is safe to show the client. */
export class MimeError extends Error {}

/** The parts of one outgoing message. buildMessage checks every header value; address lists take plain or `Name <address>` forms. */
export interface MessageFields {
  from?: string;
  to?: string[];
  cc?: string[];
  bcc?: string[];
  subject?: string;
  inReplyTo?: string;
  references?: string;
  body: string;
  /** When set, the message is multipart/alternative with `body` as the text/plain part. */
  html?: string;
}

/** The only headers buildMessage may write. The tests compare its output against this list. */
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

const MAX_ADDRESS = 998;

/** Rejects an over-long value, then every control character, including CR and LF. This is the guard against header injection. */
function checkValue(name: string, value: string, max = Infinity): string {
  if (value.length > max) throw new MimeError(`${name} is too long (limit ${max} characters)`);
  if (/[\x00-\x1f\x7f]/.test(value)) throw new MimeError(`${name} contains a control character`);
  return value;
}

const isAscii = (s: string) => /^[\x20-\x7e]*$/.test(s);

/**
 * Encodes non-ASCII text as RFC 2047 words. A word holds at most 36 bytes and never splits a character,
 * so each encoded word stays well under the 75 character limit.
 */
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

// RFC 5322 specials are refused, as unquoted they start a group, a comment or another address. The local part is a dot-atom.
export const isAddrSpec = (s: string) => s.length <= 254 && isAscii(s) && /^[^@\s,:;<>()"\\[\].]+(?:\.[^@\s,:;<>()"\\[\].]+)*@[^@\s,:;<>()"\\[\]]+$/.test(s);

// An RFC 2047 encoded word goes out unquoted, so no part of it may hold a character that means something to an address parser.
const B_TEXT = "[Bb]\\?(?=[^?])(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?";
const Q_TEXT = "[Qq]\\?(?:=[0-9A-Fa-f]{2}|[!#-'*+./0-9A-Z^_`a-z{|}~-])+";
const ENCODED_WORD = `=\\?[!#-'*+0-9A-Z^_\`a-z{|}~-]+\\?(?:${B_TEXT}|${Q_TEXT})\\?=`;
const ENCODED_WORDS = new RegExp(`^${ENCODED_WORD}(?: +${ENCODED_WORD})*$`);

/** Validates one address and returns it in header form. Throws MimeError for a refused character, an over-long address or an address part that is not plain ASCII. */
function encodeAddress(raw: string): string {
  const value = checkValue("address", raw, MAX_ADDRESS).trim();
  if (!value) throw new MimeError("empty address");
  // Found by index, not by one pattern over the whole value, which would be quadratic on a long run of spaces.
  const open = value.endsWith(">") ? value.lastIndexOf("<") : -1;
  const inner = open < 0 ? "" : value.slice(open + 1, -1);
  if (!inner || inner.includes(">")) {
    if (!isAddrSpec(value)) throw new MimeError(`invalid address: ${value}`);
    return value;
  }
  const name = value.slice(0, open).trimEnd().replace(/^"(.*)"$/, "$1");
  const addr = inner.trim();
  if (!isAddrSpec(addr)) throw new MimeError(`invalid address: ${addr}`);
  if (!name) return addr;
  // A display name that is already an RFC 2047 encoded word is kept, not encoded twice. Space between such words carries no meaning.
  if (ENCODED_WORDS.test(name)) return `${name.replace(/ +/g, " ")} <${addr}>`;
  const quoted = `"${name.replace(/(["\\])/g, "\\$1")}"`;
  // Escaping can double a name, past what one line holds.
  if (!isAscii(name) || quoted.length > 900) return `${encodedWords(name)} <${addr}>`;
  return `${quoted} <${addr}>`;
}

function addressList(name: string, list: string[] | undefined): string | null {
  if (!list || list.length === 0) return null;
  return `${name}: ${list.map(encodeAddress).join(", ")}`;
}

function wrap76(b64: string): string {
  return b64.replace(/(.{76})/g, "$1\r\n").replace(/\r\n$/, "");
}

/**
 * Returns the message with CRLF line endings. With `html` set it is multipart/alternative, otherwise a single text/plain part.
 * Throws MimeError for a bad address or a control character in any header value.
 */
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
  lines.push("MIME-Version: 1.0");
  const header = (extra: string[]) => [...lines, ...extra].filter((l): l is string => l !== null).join("\r\n");
  if (f.html === undefined) return `${header(part("plain"))}\r\n\r\n${encodeBody(f.body)}\r\n`;
  // The parts run from plainest to richest (text, then HTML), as RFC 2046 expects.
  const boundary = `=_${crypto.randomUUID().replace(/-/g, "")}`;
  const parts = ([["plain", f.body], ["html", f.html]] as const).map(([type, text]) => `--${boundary}\r\n${part(type).join("\r\n")}\r\n\r\n${encodeBody(text)}\r\n`);
  return `${header([`Content-Type: multipart/alternative;\r\n boundary="${boundary}"`])}\r\n\r\n${parts.join("")}--${boundary}--\r\n`;
}

function part(type: "plain" | "html"): string[] {
  return [`Content-Type: text/${type}; charset=UTF-8`, "Content-Transfer-Encoding: base64"];
}

/** Base64 body with CRLF line breaks, wrapped at 76 characters. */
function encodeBody(text: string): string {
  return wrap76(toB64(enc.encode(text.replace(/\r\n|\r|\n/g, "\r\n"))));
}

/** Base64url form of a message, the encoding the Gmail drafts API expects in `raw`. */
export function toRaw(message: string): string {
  return toB64Url(enc.encode(message));
}
