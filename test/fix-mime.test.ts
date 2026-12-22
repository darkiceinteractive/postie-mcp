import { describe, expect, it } from "vitest";
import { MimeError, buildMessage, type MessageFields } from "../src/mime";
import { strictAddresses } from "./strict-addresses";

const base = { to: ["a@example.test"], subject: "Hi", body: "x" };
const headerLines = (msg: string) => msg.split("\r\n\r\n")[0].split("\r\n");
const unfolded = (msg: string, name: string) =>
  msg.split("\r\n\r\n")[0].replace(/\r\n(?=[ \t])/g, "").split("\r\n").find((l) => l.startsWith(`${name}:`))!.slice(name.length + 2);
const decodeWords = (value: string) =>
  [...value.matchAll(/=\?UTF-8\?B\?([^?]+)\?=/g)].map((m) => new TextDecoder().decode(Uint8Array.from(atob(m[1]), (c) => c.charCodeAt(0)))).join("");

// The clock in the test runtime only moves across I/O or a timer.
const now = async () => {
  await new Promise((resolve) => setTimeout(resolve, 0));
  return Date.now();
};

// Shared runners are slow and uneven, so growth is what counts: 4 times the input may take under 8 times as long.
async function expectLinear(work: (size: number) => () => void, size: number) {
  const [small, large] = [work(size), work(4 * size)];
  const cost = async (run: () => void, repeat: number) => {
    let best = Infinity;
    for (let i = 0; i < 3; i++) {
      const start = await now();
      for (let n = 0; n < repeat; n++) run();
      best = Math.min(best, (await now()) - start);
    }
    return best;
  };
  const start = await now();
  large();
  expect((await now()) - start).toBeLessThan(2000);
  // Enough repeats to be measured in whole milliseconds.
  let repeat = 1;
  let base = await cost(small, repeat);
  while (base < 20) base = await cost(small, (repeat *= 2));
  expect((await cost(large, repeat)) / base).toBeLessThan(8);
}

function expectFolded(msg: string) {
  for (const line of headerLines(msg)) {
    expect(line).toMatch(/^[\x20-\x7e]*$/);
    expect(line.length).toBeLessThanOrEqual(998);
    expect(line.trim()).not.toBe("");
  }
}

describe("parse time and length caps", () => {
  it.each<[string, (gap: string) => Partial<MessageFields>]>([
    ["address name", (gap) => ({ to: [`a${gap}b <a@example.test>`] })],
    ["bare address", (gap) => ({ to: [`a${gap}@example.test`] })],
    ["from", (gap) => ({ from: `a${gap}<a@example.test>` })],
    ["subject", (gap) => ({ subject: `a${gap}b` })],
    ["In-Reply-To", (gap) => ({ inReplyTo: `<a@b>${gap}<c@d>` })],
    ["References", (gap) => ({ references: `<a@b>${gap}<c@d>` })],
  ])("refuses 100,000 spaces in %s, in linear time", async (_label, fields) => {
    const refuse = (size: number) => {
      const input = { ...base, ...fields(" ".repeat(size)) };
      return () => expect(() => buildMessage(input)).toThrow(/too long/);
    };
    await expectLinear(refuse, 25_000);
  });

  it("parses many near-limit addresses with long inner whitespace in linear time", async () => {
    const build = (size: number) => {
      const to = Array.from({ length: 200 }, () => `a${" ".repeat(size)}b <a@example.test>`);
      return () => void buildMessage({ ...base, to });
    };
    // Both sizes stay under the length at which a name is encoded instead of quoted, which costs more per character.
    await expectLinear(build, 200);
  });

  it("states the limit for an over-long address and header value", () => {
    expect(() => buildMessage({ ...base, to: [`${"n".repeat(1000)} <a@example.test>`] })).toThrow(new MimeError("address is too long (limit 998 characters)"));
    expect(() => buildMessage({ ...base, to: [`${"a".repeat(250)}@example.test`] })).toThrow(/invalid address/);
    expect(() => buildMessage({ ...base, subject: "s".repeat(16_385) })).toThrow(new MimeError("Subject is too long (limit 16384 characters)"));
  });
});

describe("control and separator characters", () => {
  const banned = ["\u0080", "\u0085", "\u009f", "\u2028", "\u2029"];
  it.each(banned)("refuses %j in every header value", (ch) => {
    for (const fields of [
      { subject: `a${ch}b` },
      { inReplyTo: `<a${ch}@b>` },
      { references: `<a@b>${ch}<c@d>` },
      { to: [`Na${ch}me <a@example.test>`] },
      { cc: [`a@example.test${ch}`] },
      { bcc: [`=?UTF-8?B?${ch}?= <a@example.test>`] },
      { from: `Me${ch} <a@example.test>` },
    ]) {
      expect(() => buildMessage({ ...base, ...fields }), JSON.stringify(fields)).toThrow(/control character/);
    }
  });

  it("refuses a non-ASCII message id", () => {
    expect(() => buildMessage({ ...base, inReplyTo: "<é@example.test>" })).toThrow(/In-Reply-To/);
    expect(() => buildMessage({ ...base, references: "<é@example.test>" })).toThrow(/References/);
  });
});

describe("ASCII header lines", () => {
  it("encodes a display name shaped like an encoded word that holds raw non-ASCII", () => {
    const name = "=?UTF-8?Q?Zoë?=";
    const msg = buildMessage({ ...base, to: [`${name} <a@example.test>`] });
    expectFolded(msg);
    expect(decodeWords(unfolded(msg, "To"))).toBe(name);
  });

  it("keeps an ASCII encoded word as it is", () => {
    const msg = buildMessage({ ...base, to: ["=?UTF-8?B?Sm8=?= <a@example.test>"] });
    expect(msg).toContain("To: =?UTF-8?B?Sm8=?= <a@example.test>\r\n");
  });
});

describe("encoded words in display names", () => {
  const fields = ["from", "to", "cc", "bcc"] as const;
  const written = (field: (typeof fields)[number], address: string) => {
    const msg = buildMessage({ ...base, to: undefined, [field]: field === "from" ? address : [address, "z@example.test"] });
    return unfolded(msg, field[0].toUpperCase() + field.slice(1));
  };
  const hidden = [
    ...["Q", "q", "B", "b"].map((encoding) => `=?x?${encoding}?<evil@attacker.test>,?=`),
    "=?x,evil@attacker.test,?Q?a?=",
    "=?<evil@attacker.test>,?B?Sm8=?=",
    ...[..."<>,;:@\"()[]\\"].flatMap((c) => [`=?x?Q?a${c}b?=`, `=?x?B?Sm8${c}?=`, `=?x${c}?Q?a?=`]),
    "=?UTF-8?Q?a?= =?x?Q?<evil@attacker.test>,?=",
    "=?x?Q?<evil@attacker.test>,?= =?UTF-8?Q?a?=",
  ];
  const malformed = ["=?UTF-8?Q??=", "=?UTF-8?B??=", "=?UTF-8?B?Sm8?=", "=?UTF-8?B?Sm=8?=", "=?UTF-8?Q?=4?=", "=?UTF-8?Q?=ZZ?=", "=?UTF-8?X?a?=", "=??Q?a?=", "=?UTF-8?Q?a?==?UTF-8?Q?b?=", "=?UTF-8?Q?a?b?="];

  for (const field of fields) {
    it(`cannot add a recipient to ${field}`, () => {
      const others = field === "from" ? [] : ["z@example.test"];
      for (const name of [...hidden, ...malformed]) {
        const value = written(field, `${name} <a@example.test>`);
        expect(strictAddresses(value), name).toEqual(["a@example.test", ...others]);
        expect(value, name).toContain(`"${name.replace(/(["\\])/g, "\\$1")}" <a@example.test>`);
      }
    });

    it(`passes well formed ones through in ${field}`, () => {
      for (const name of ["=?UTF-8?B?Sm8=?=", "=?iso-8859-1?q?Andr=E9_St._Jo?=", "=?UTF-8*en?Q?a?= =?UTF-8?B?Sm9obg==?="]) {
        expect(written(field, `${name} <a@example.test>`)).toContain(`${name} <a@example.test>`);
      }
    });
  }

  it("refuses an address part that a parser could read as a group, a comment or a list", () => {
    for (const address of ["friends:a@example.test", "a;b@example.test", "a(b)@example.test", "a@example.test;", "a\\b@example.test"]) {
      expect(() => buildMessage({ ...base, to: [address] }), address).toThrow(/invalid address/);
      expect(() => buildMessage({ ...base, to: [`Jo <${address}>`] }), address).toThrow(/invalid address/);
    }
  });
});

describe("folding", () => {
  const subject = "weekly status report ".repeat(100).trim();
  const references = Array.from({ length: 60 }, (_, i) => `<message-${i}@mail.example.test>`).join(" ");
  const to = Array.from({ length: 50 }, (_, i) => `Recipient Number ${i} <user${i}@example.test>`);

  it("folds a long ASCII subject, references and address list to 78 characters", () => {
    const msg = buildMessage({ ...base, to, subject, references });
    expectFolded(msg);
    for (const line of headerLines(msg)) expect(line.length).toBeLessThanOrEqual(78);
    expect(unfolded(msg, "Subject")).toBe(subject);
    expect(unfolded(msg, "References")).toBe(references);
    expect(unfolded(msg, "To")).toBe(to.map((a) => a.replace(/^(.*) </, '"$1" <')).join(", "));
  });

  it("folds between message ids that touch", () => {
    const msg = buildMessage({ ...base, references: references.replaceAll(" ", "") });
    expectFolded(msg);
    expect(unfolded(msg, "References")).toBe(references);
  });

  it("encodes a subject that has no place to fold", () => {
    for (const long of ["a".repeat(2000), `a${" ".repeat(2000)}b`]) {
      const msg = buildMessage({ ...base, subject: long });
      expectFolded(msg);
      expect(decodeWords(unfolded(msg, "Subject"))).toBe(long);
    }
  });

  it("does not split an encoded word or a long message id", () => {
    const word = `=?UTF-8?Q?${"a".repeat(60)}?=`;
    const id = `<${"i".repeat(200)}@example.test>`;
    const msg = buildMessage({ ...base, subject: `${word} ${word}`, inReplyTo: id });
    expectFolded(msg);
    expect(headerLines(msg).filter((l) => l.includes(word))).toHaveLength(2);
    expect(headerLines(msg)).toContain(` ${id}`);
  });

  it("refuses a message id too long for one line", () => {
    expect(() => buildMessage({ ...base, references: `<${"i".repeat(1200)}@example.test>` })).toThrow(/References is too long/);
  });

  it("never leaves a whitespace-only line or an over-long one", () => {
    const space = " ".repeat(900);
    for (const fields of [
      { subject: `${space}x` },
      { subject: `x${space}` },
      { subject: space },
      { to: [`"${space}" <a@example.test>`] },
      { to: [`${'\\'.repeat(980)} <a@example.test>`] },
      { to: [`=?UTF-8?B?Sm8=?=${space}=?UTF-8?B?Sm8=?= <a@example.test>`] },
    ]) {
      expectFolded(buildMessage({ ...base, ...fields }));
    }
  });
});
