// Property: whatever goes in, buildMessage either throws MimeError or returns a message whose header block holds only the
// headers that were asked for, each once, all allowed, none added by the text of a value. Every header line is ASCII,
// at most 998 characters, free of control and separator characters, and parse time grows linearly with the input.
// A strict parser reads as many addresses from each address header as were given.
// Inputs are generated from a fixed seed; a failure prints the case seed and a reduced input that still fails.
import { expect, it } from "vitest";
import { ALLOWED_HEADERS, MimeError, buildMessage, type MessageFields } from "../src/mime";
import { strictAddresses } from "./strict-addresses";

const SEED = 0x5eed1234;
const RUNS = 10_000;

// mulberry32
function prng(seed: number) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
type Rand = () => number;
const int = (r: Rand, n: number) => Math.floor(r() * n);
const pick = <T>(r: Rand, items: readonly T[]): T => items[int(r, items.length)];

const PLAIN = ["a", "Z", "7", " ", "hello", ".", "-", "_", "@", "<", ">", ",", ":", ";", '"', "\\", "(", ")", "[", "]", "=", "?", "é", "日本", "😀"];
const HOSTILE = [
  "\r", "\n", "\r\n", "\x80", "\x9f", "=?é?Q?é?=", "\r\n ", "\n\t", "\r\n\r\n", "\0", "\x0b", "\x0c", "\t", "\x7f", "\x85", "\u00a0", "\u2028", "\u2029", "\ufeff", "\ud800", "\udfff",
  "\r\nBcc: injected@example.test", "\nX-Injected: 1", "\r\n\r\ninjected body", "=?UTF-8?B?", "?=", "=?UTF-8?Q?=0D=0A?=", "=?utf-8?B?DQpCY2M6IHg=?=", "> <", "<a@example.test>",
  "=?x?Q?<evil@attacker.test>,?=", "=?x?B?<evil@attacker.test>,?=", "=?x,evil@attacker.test,?Q?a?=",
];
const EDGE_SPACE = ["", "", "", " ", "   ", "\t", "\r\n", "\n", "\u00a0", "\u2028"];

function text(r: Rand, hostility: number): string {
  let out = "";
  const length = r() < 0.004 ? 2000 + int(r, 4000) : int(r, 14);
  while (out.length < length) out += r() < hostility ? pick(r, HOSTILE) : pick(r, PLAIN);
  if (r() < 0.001) out += " ".repeat(20_000);
  if (r() < 0.01) out += pick(r, ["a", "é", " ", "😀"]).repeat(1000 + int(r, 3000));
  return r() < hostility ? pick(r, EDGE_SPACE) + out + pick(r, EDGE_SPACE) : out;
}

// Shaped like an RFC 2047 encoded word, often with something in it that must not go out unquoted.
function encodedWord(r: Rand): string {
  const part = (safe: string) => pick(r, [safe, safe, "", "<evil@attacker.test>,", `${safe}${pick(r, PLAIN)}${safe}`]);
  return `=?${part("x")}?${pick(r, ["Q", "q", "B", "b"])}?${part("Sm8=")}?=`;
}

function address(r: Rand, hostility: number): string {
  const local = r() < 0.85 ? pick(r, ["a", "first.last", "x+y", "o'neil"]) : text(r, hostility);
  const addr = `${local}@${r() < 0.9 ? "example.test" : text(r, hostility)}`;
  const name = () => pick(r, ["Jo", "Doe, Jo", '"Jo"', "Zoë 日本", "=?UTF-8?B?Sm8=?=", "=?é?B?Sm8=?= =?UTF-8?Q?x?=", "a\\b", encodedWord(r), `${encodedWord(r)} ${encodedWord(r)}`]);
  switch (int(r, 6)) {
    case 0: return addr;
    case 1: return `<${addr}>`;
    case 2: return `${name()} <${addr}>`;
    case 3: return `${text(r, hostility)} <${addr}>`;
    case 4: return pick(r, EDGE_SPACE) + `${name()}${pick(r, EDGE_SPACE)}<${addr}>` + pick(r, EDGE_SPACE);
    default: return text(r, hostility);
  }
}

function fields(r: Rand): MessageFields {
  const hostility = pick(r, [0, 0, 0.02, 0.1, 0.4]);
  const maybe = <T>(p: number, make: () => T) => (r() < p ? make() : undefined);
  const list = () => Array.from({ length: int(r, 4) }, () => address(r, hostility));
  const messageId = () => (r() < 0.7 ? `<${int(r, 1e6)}@example.test>` : text(r, hostility));
  return {
    from: maybe(0.4, () => address(r, hostility)),
    to: maybe(0.8, list),
    cc: maybe(0.3, list),
    bcc: maybe(0.3, list),
    subject: maybe(0.85, () => text(r, hostility)),
    inReplyTo: maybe(0.35, messageId),
    references: maybe(0.35, messageId),
    body: text(r, hostility),
    html: maybe(0.3, () => text(r, hostility)),
  };
}

const decodeBody = (b64: string) => new TextDecoder("utf-8", { fatal: false, ignoreBOM: true }).decode(Uint8Array.from(atob(b64.replace(/\r\n/g, "")), (c) => c.charCodeAt(0)));
const sent = (body: string) => new TextDecoder("utf-8", { fatal: false, ignoreBOM: true }).decode(new TextEncoder().encode(body.replace(/\r\n|\r|\n/g, "\r\n")));

/** Header names of one block, with continuation lines folded back. Returns a reason instead when a line is not legal. */
function headerNames(block: string): string[] | string {
  const names: string[] = [];
  for (const line of block.split("\r\n")) {
    if (/[\r\n]/.test(line)) return `bare CR or LF in a header line ${JSON.stringify(line.slice(0, 80))}`;
    if (!/^[\x20-\x7e]*$/.test(line)) return `header line is not printable ASCII ${JSON.stringify(line.slice(0, 80))}`;
    if (line.length > 998) return `header line of ${line.length} characters`;
    if (/^[ \t]/.test(line)) {
      if (!names.length || !line.trim()) return `bad folded line ${JSON.stringify(line.slice(0, 80))}`;
      continue;
    }
    const m = /^([!-9;-~]+):/.exec(line);
    if (!m) return `not a header line ${JSON.stringify(line.slice(0, 80))}`;
    names.push(m[1]);
  }
  return names;
}

function sameSet(where: string, names: string[] | string, expected: string[]): string | null {
  if (typeof names === "string") return `${where}: ${names}`;
  const allowed: readonly string[] = ALLOWED_HEADERS;
  for (const name of names) {
    if (/^x-/i.test(name)) return `${where}: X- header ${name}`;
    if (!allowed.includes(name)) return `${where}: header ${name} is not in the allow-list`;
  }
  return [...names].sort().join() === [...expected].sort().join() ? null : `${where}: headers ${names} where ${expected} were asked for`;
}

/** Null when the property holds for this input. */
function check(f: MessageFields): { built: boolean; problem: string | null } {
  let message: string;
  try {
    message = buildMessage(f);
  } catch (e) {
    return { built: false, problem: e instanceof MimeError ? null : `threw ${String(e)} instead of MimeError` };
  }
  return { built: true, problem: inspect(f, message) };
}

function inspect(f: MessageFields, message: string): string | null {
  if (/\r(?!\n)|(?<!\r)\n/.test(message)) return "bare CR or LF in the message";
  const end = message.indexOf("\r\n\r\n");
  if (end < 0) return "no blank line ends the header block";
  const expected = [
    ...(f.from ? ["From"] : []),
    ...(f.to?.length ? ["To"] : []),
    ...(f.cc?.length ? ["Cc"] : []),
    ...(f.bcc?.length ? ["Bcc"] : []),
    ...(f.subject !== undefined ? ["Subject"] : []),
    ...(f.inReplyTo ? ["In-Reply-To"] : []),
    ...(f.references ? ["References"] : []),
    "MIME-Version",
    "Content-Type",
    ...(f.html === undefined ? ["Content-Transfer-Encoding"] : []),
  ];
  const top = sameSet("header block", headerNames(message.slice(0, end)), expected);
  if (top) return top;
  const unfolded = message.slice(0, end).replace(/\r\n(?=[ \t])/g, "").split("\r\n");
  for (const [name, given] of [["From", f.from ? 1 : 0], ["To", f.to?.length ?? 0], ["Cc", f.cc?.length ?? 0], ["Bcc", f.bcc?.length ?? 0]] as const) {
    if (!given) continue;
    const value = unfolded.find((l) => l.startsWith(`${name}:`))!.slice(name.length + 1);
    let read: string[];
    try {
      read = strictAddresses(value);
    } catch (e) {
      return `${name}: ${(e as Error).message}`;
    }
    if (read.length !== given) return `${name}: ${read.length} addresses where ${given} were given`;
  }
  const rest = message.slice(end + 4);
  if (f.html === undefined) return decodeBody(rest) === sent(f.body) ? null : "body does not decode to the text given";

  const boundary = /boundary="([^"]+)"/.exec(message.slice(0, end))?.[1];
  if (!boundary) return "no boundary";
  const pieces = rest.split(`--${boundary}`);
  if (pieces.length !== 4 || pieces[0] !== "" || pieces[3] !== "--\r\n") return "multipart does not hold exactly two parts";
  for (const [i, body] of [f.body, f.html].entries()) {
    const piece = pieces[i + 1];
    const split = piece.indexOf("\r\n\r\n");
    const bad = sameSet(`part ${i}`, headerNames(piece.slice(2, split)), ["Content-Type", "Content-Transfer-Encoding"]);
    if (bad) return bad;
    if (decodeBody(piece.slice(split + 4)) !== sent(body)) return `part ${i} does not decode to the text given`;
  }
  return null;
}

/** Removes fields, list entries and characters while the input still fails. */
function reduce(failing: MessageFields): MessageFields {
  let best = failing;
  const smaller = (v: any): any[] => {
    if (typeof v === "string") {
      const half = Math.ceil(v.length / 2);
      return v.length ? [v.slice(half), v.slice(0, -half), ...(v.length <= 60 ? [...v].map((_, i) => v.slice(0, i) + v.slice(i + 1)) : [])] : [];
    }
    if (Array.isArray(v)) return v.flatMap((item, i) => [v.toSpliced(i, 1), ...smaller(item).map((s) => v.with(i, s))]);
    return [];
  };
  for (let again = true, steps = 0; again && steps < 2000; ) {
    again = false;
    for (const key of Object.keys(best) as (keyof MessageFields)[]) {
      const options = [...(key === "body" ? [] : [undefined]), ...smaller(best[key])];
      for (const value of options) {
        if (value === best[key]) continue;
        const candidate = { ...best, [key]: value } as MessageFields;
        steps++;
        if (!check(candidate).problem) continue;
        best = candidate;
        again = true;
        break;
      }
    }
  }
  return best;
}

it(`keeps the header rules for ${RUNS} generated messages`, { timeout: 120_000 }, () => {
  let built = 0;
  for (let i = 0; i < RUNS; i++) {
    const seed = SEED + i;
    const input = fields(prng(seed));
    const result = check(input);
    if (result.built) built++;
    if (result.problem) {
      const small = reduce(input);
      expect.fail(`seed ${seed}: ${check(small).problem}\nreduced input: ${JSON.stringify(small).slice(0, 2000)}`);
    }
  }
  console.log(`mime fuzz: seed ${SEED}, ${RUNS} inputs, ${built} built, ${RUNS - built} refused`);
  // A generator that drifted to all-valid or all-invalid input would prove nothing.
  expect(built).toBeGreaterThan(RUNS / 5);
  expect(RUNS - built).toBeGreaterThan(RUNS / 5);
});

// Timed across a timer because the clock in this runtime does not move during plain computation.
const now = async () => {
  await new Promise((resolve) => setTimeout(resolve, 0));
  return Date.now();
};

const RUN = 100_000;
it.each([" ", "a", "é", "\\", '"', "<", ">", "@", "=?", "?= =?UTF-8?Q?"])("parses a long run of %j in linear time", async (unit) => {
  const run = unit.repeat(Math.ceil(RUN / unit.length));
  // Under the address and header caps, many times over, so every value goes through the whole parser.
  const long = unit.repeat(Math.floor(900 / unit.length));
  const inputs: MessageFields[] = [
    { body: "", to: [run], from: `${run} <a@example.test>`, subject: run, references: run },
    ...[`a${long}b <a@example.test>`, `${long}@`, `<${long}>`].map((a) => ({ body: "", to: Array<string>(100).fill(a) })),
    { body: "", subject: unit.repeat(Math.floor(16_000 / unit.length)) },
    { body: "", references: unit.repeat(Math.floor(16_000 / unit.length)) },
  ];
  const start = await now();
  for (const input of inputs) expect(check(input).problem?.startsWith("threw") ?? false).toBe(false);
  expect((await now()) - start).toBeLessThan(1000);
});

it.each(["from", "to", "cc", "bcc", "subject", "inReplyTo", "references"] as const)("refuses a line break inside %s", (key) => {
  for (const eol of ["\r", "\n", "\r\n"]) {
    const value = `a@example.test${eol}Bcc: injected@example.test`;
    const list = key === "to" || key === "cc" || key === "bcc";
    expect(() => buildMessage({ body: "", [key]: list ? [value] : value })).toThrow(MimeError);
  }
});
