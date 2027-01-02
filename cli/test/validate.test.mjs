import { test } from "node:test";
import assert from "node:assert/strict";
import { normUrl, readInputs, redact, clip, genKey, checkTokenKey, normOwnerEmails, ValidationError } from "../lib/validate.mjs";

test("normUrl returns the origin without a trailing slash", () => {
  assert.equal(normUrl("https://x.me.workers.dev/"), "https://x.me.workers.dev");
  assert.equal(normUrl("  https://x.me.workers.dev  "), "https://x.me.workers.dev");
  assert.equal(normUrl("http://localhost:8787"), "http://localhost:8787");
  assert.equal(normUrl("http://127.0.0.1:8787/"), "http://127.0.0.1:8787");
  assert.equal(normUrl("http://[::1]:8787"), "http://[::1]:8787");
});

test("normUrl rejects everything stricter than an https origin", () => {
  for (const bad of [
    "http://example.com", "ftp://x.example.test", "https://user:pw@x.example.test", "https://user@x.example.test",
    "https://x.example.test/path", "https://x.example.test/?q=1", "https://x.example.test?q=1", "https://x.example.test/#frag",
    "https://x.example.test#frag", "https://x.example.test/..", "https://x.example.test\x00", "https://x.exam\nple.test",
    "https://", "", "not a url", "javascript:alert(1)", "https://x .example.test", "https://exämple.test",
  ]) {
    assert.throws(() => normUrl(bad), ValidationError, JSON.stringify(bad));
  }
});

test("values with control or non-printable characters are rejected and the error names only the variable", () => {
  for (const ch of ["\n", "\r", "\0", "\x0b", "\x85", " ", " ", "​"]) {
    const secret = "visible-part" + ch + "hidden-part";
    assert.throws(() => readInputs({ OWNER_EMAILS: "a@example.test", GOOGLE_CLIENT_SECRET: secret }, ""), (e) => {
      assert.ok(e instanceof ValidationError);
      assert.match(e.message, /GOOGLE_CLIENT_SECRET/);
      assert.ok(!e.message.includes("visible-part") && !e.message.includes("hidden-part"));
      return true;
    }, JSON.stringify(ch));
  }
});

test("stdin JSON overrides the environment and is validated", () => {
  const v = readInputs({ GOOGLE_CLIENT_ID: "from-env-1234" }, JSON.stringify({ GOOGLE_CLIENT_ID: "from-stdin-1234" }));
  assert.equal(v.GOOGLE_CLIENT_ID, "from-stdin-1234");
  assert.throws(() => readInputs({}, "not json"), ValidationError);
  assert.throws(() => readInputs({}, "[]"), ValidationError);
  assert.throws(() => readInputs({}, JSON.stringify({ GOOGLE_CLIENT_ID: "a\nb" })), /GOOGLE_CLIENT_ID/);
  assert.throws(() => readInputs({}, JSON.stringify({ GOOGLE_CLIENT_ID: 5 })), /GOOGLE_CLIENT_ID must be a string/);
});

test("OWNER_EMAILS is split, validated and lower-cased", () => {
  assert.equal(normOwnerEmails(" A@Example.test, b@EXAMPLE.test ,a@example.test"), "a@example.test,b@example.test");
  for (const bad of ["", ",", "nope", "a@b", "a@example.test b@example.test", "a@@example.test"]) {
    assert.throws(() => normOwnerEmails(bad), /OWNER_EMAILS/, bad);
  }
});

test("TOKEN_KEY must decode to exactly 32 bytes", () => {
  const good = genKey();
  assert.equal(Buffer.from(good, "base64").length, 32);
  assert.equal(checkTokenKey(good), good);
  for (const bad of ["short", Buffer.alloc(31).toString("base64"), Buffer.alloc(33).toString("base64"), "!!!!" + good.slice(4), good + "="]) {
    assert.throws(() => checkTokenKey(bad), /TOKEN_KEY/, bad);
  }
  assert.throws(() => readInputs({ TOKEN_KEY: "new-key-value-1234" }, ""), /TOKEN_KEY/);
});

test("redaction happens before truncation", () => {
  const secret = "csecret-test-5678";
  // 290 characters follow the secret, so cutting to the last 300 first would keep its final 10 characters.
  const text = "x".repeat(50) + secret + "y".repeat(290);
  assert.ok(text.slice(-300).includes("5678"), "precondition: truncating first would leak a fragment");
  assert.ok(!text.slice(-300).includes(secret), "precondition: the whole value is cut, so only a fragment check can catch it");
  const out = clip(text, [secret], 300);
  assert.ok(!out.includes("5678"));
  assert.ok(!out.includes("-test-"));
  assert.ok(out.includes("[redacted]"));
  assert.equal(redact("a secret-value b", ["secret-value"]), "a [redacted] b");
});

test("clipping keeps the end of the text and never starts inside a line", () => {
  const lines = Array.from({ length: 40 }, (_, i) => `line ${i} of the output`);
  const out = clip(lines.join("\n"), []).split("\n");
  assert.deepEqual(out, lines.slice(-out.length));
  assert.ok(out.length > 10 && out.length < 20, String(out.length));
  const long = `Please go to https://example.test/${"a/".repeat(200)} first.`;
  assert.equal(clip(`earlier\n${long}`, []), long);
  assert.equal(clip("  short  \n", []), "short");
});

test("every non-empty secret value is redacted, whatever its length", () => {
  assert.equal(redact("pw=ab and c", ["ab", "c", ""]), "pw=[redacted] and [redacted]");
  assert.equal(redact("abc abcd", ["abc", "abcd"]), "[redacted] [redacted]");
});

test("overlapping secret values are merged into one redaction and leave no suffix", () => {
  assert.equal(redact("xyzw", ["xyz", "yzw"]), "[redacted]");
  assert.equal(redact("xyzw", ["yzw", "xyz"]), "[redacted]");
  assert.equal(redact("a xyzw b", ["xyz", "yzw"]), "a [redacted] b");
  assert.equal(redact("abcdefg", ["abc", "cde", "efg"]), "[redacted]");
  assert.equal(redact("xyz yzw", ["xyz", "yzw"]), "[redacted] [redacted]");
  assert.equal(redact("aaaa", ["aaa"]), "[redacted]");
  assert.equal(redact("nothing here", ["xyz"]), "nothing here");
});

test("client id and secret are trimmed from env and stdin; other values are not", () => {
  const v = readInputs({ GOOGLE_CLIENT_ID: "  id-1234 \n", GOOGLE_CLIENT_SECRET: "\tsecret-5678\r\n" }, "");
  assert.equal(v.GOOGLE_CLIENT_ID, "id-1234");
  assert.equal(v.GOOGLE_CLIENT_SECRET, "secret-5678");
  const s = readInputs({}, JSON.stringify({ GOOGLE_CLIENT_ID: " id-9 ", GOOGLE_CLIENT_SECRET: "sec-9\n" }));
  assert.deepEqual([s.GOOGLE_CLIENT_ID, s.GOOGLE_CLIENT_SECRET], ["id-9", "sec-9"]);
  assert.throws(() => readInputs({ GOOGLE_CLIENT_SECRET: "in\nside" }, ""), /GOOGLE_CLIENT_SECRET/);
  assert.throws(() => readInputs({ GOOGLE_CLIENT_ID: " \n " }, ""), /GOOGLE_CLIENT_ID is empty/);
});

test("normUrl hostnames are limited to letters, digits, dots and hyphens", () => {
  for (const bad of ["https://a&b.example.test", "https://a;b.example.test", "https://a|b.example.test", "https://a`b.example.test",
    "https://a$b.example.test", "https://a(b).example.test", "https://a%26b.example.test", "https://a'b.example.test", "https://a^b.example.test"]) {
    assert.throws(() => normUrl(bad), ValidationError, bad);
  }
  assert.equal(normUrl("https://a-b.c1.example.test"), "https://a-b.c1.example.test");
});
