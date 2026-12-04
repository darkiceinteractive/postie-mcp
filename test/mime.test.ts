import { describe, expect, it } from "vitest";
import { ALLOWED_HEADERS, MimeError, buildMessage } from "../src/mime";

const headerNames = (msg: string) => {
  const head = msg.split("\r\n\r\n")[0].replace(/\r\n[ \t]+/g, " ");
  return head.split("\r\n").map((l) => l.slice(0, l.indexOf(":")));
};

describe("RFC 822 builder", () => {
  it("rejects CR or LF in every header value", () => {
    const base = { to: ["a@example.test"], subject: "Hi", body: "x" };
    expect(() => buildMessage({ ...base, subject: "Hi\r\nBcc: evil@example.test" })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, subject: "Hi\nX-Injected: 1" })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, to: ["a@example.test\r\nBcc: evil@example.test"] })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, cc: ["Name <a@example.test>\n"] })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, bcc: ["a@example.test\r"] })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, from: "me@example.test\nX-A: b" })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, inReplyTo: "<a@b>\r\nX-A: b" })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, references: "<a@b>\nX-A: b" })).toThrow(MimeError);
  });

  it.each(["\t", "\x00", "\x01", "\x0b", "\x1b", "\x1f", "\x7f"])("rejects control character %j in every header value and address field", (ch) => {
    const base = { to: ["a@example.test"], subject: "Hi", body: "x" };
    expect(() => buildMessage({ ...base, subject: `Hi${ch}there` })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, to: [`a@example.test${ch}`] })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, cc: [`Na${ch}me <a@example.test>`] })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, bcc: [`"Na${ch}me" <a@example.test>`] })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, from: `Me${ch} <me@example.test>` })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, inReplyTo: `<a${ch}@b>` })).toThrow(MimeError);
    expect(() => buildMessage({ ...base, references: `<a@b>${ch}<c@d>` })).toThrow(MimeError);
  });

  it("emits no header outside the allowed list and no generator names", () => {
    const msg = buildMessage({
      from: "me@example.test",
      to: ["a@example.test"],
      cc: ["b@example.test"],
      bcc: ["c@example.test"],
      subject: "Résumé for Zoë",
      inReplyTo: "<x@example.test>",
      references: "<w@example.test> <x@example.test>",
      body: "Line one\nLine two",
    });
    const allowed = new Set(ALLOWED_HEADERS.map((h) => h.toLowerCase()));
    for (const name of headerNames(msg)) expect(allowed.has(name.toLowerCase()), name).toBe(true);
    expect(msg).not.toMatch(/^X-/im);
    expect(msg).not.toMatch(/user-agent|claude|anthropic|openai|chatgpt|mailer|generated/i);
  });

  it("encodes a UTF-8 subject as RFC 2047 words and the body as base64", () => {
    const msg = buildMessage({ to: ["a@example.test"], subject: "Café déjà vu ☕ ".repeat(6), body: "naïve ☕" });
    const subject = msg.split("\r\n\r\n")[0].replace(/\r\n /g, " ").split("\r\n").find((l) => l.startsWith("Subject:"))!;
    const words = [...subject.matchAll(/=\?UTF-8\?B\?([^?]+)\?=/g)];
    expect(words.length).toBeGreaterThan(1);
    const decoded = words.map((w) => new TextDecoder().decode(Uint8Array.from(atob(w[1]), (c) => c.charCodeAt(0)))).join("");
    expect(decoded).toBe("Café déjà vu ☕ ".repeat(6));
    for (const line of msg.split("\r\n")) expect(line.length).toBeLessThanOrEqual(78);
    const body = msg.split("\r\n\r\n")[1].replace(/\r\n/g, "");
    expect(new TextDecoder().decode(Uint8Array.from(atob(body), (c) => c.charCodeAt(0)))).toBe("naïve ☕");
  });
});
