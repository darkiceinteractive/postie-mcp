import { describe, expect, it, vi } from "vitest";
import { buildMessage, threadIds } from "../src/mime";
import { recipient } from "../src/outlook-tools";
import { bareAddress } from "../src/tool-common";
import { TOOL_BY_NAME, type ToolCtx } from "../src/tools";
import { strictAddresses } from "./strict-addresses";

type Headers = Record<string, string>;
const received = (over: Headers = {}) =>
  Object.entries({ From: "Bob <bob@example.test>", To: "owner@example.test", Subject: "Plan", "Message-ID": "<1@example.test>", ...over }).map(([name, value]) => ({ name, value }));

async function run(tool: "reply_draft" | "forward_draft", over: Headers, args: object = {}) {
  const createDraft = vi.fn(async (_raw: string) => ({ id: "d1" }));
  const message = { id: "m1", threadId: "t1", payload: { headers: received(over) } };
  const gmail = { getThread: async () => ({ messages: [message] }), getMessage: async () => message, createDraft };
  const row = TOOL_BY_NAME.get(tool)!;
  const ctx = { alias: "a", email: "owner@example.test", provider: "google", gmail } as unknown as ToolCtx;
  const target = tool === "reply_draft" ? { thread_id: "t1", body: "ok" } : { message_id: "m1", to: ["to@example.test"] };
  const result = (await row.handler(ctx, row.input.parse({ account: "a", ...target, ...args }))) as { to?: string[]; cc?: string[] };
  const block = atob(createDraft.mock.calls[0][0].replace(/-/g, "+").replace(/_/g, "/")).split("\r\n\r\n")[0];
  const value = (name: string) => block.replace(/\r\n(?=[ \t])/g, "").split("\r\n").find((l) => l.startsWith(`${name}:`))?.slice(name.length + 1).trim();
  return { result, value };
}

const TRICKS: [string, string][] = [
  ['"<evil@bad.test>" <real@good.test>', "real@good.test"],
  ['"<real@good.test>" <evil@bad.test>', "evil@bad.test"],
  ['"a \\" <evil@bad.test> \\"" <real@good.test>', "real@good.test"],
  ['"a \\\\" <real@good.test>', "real@good.test"],
  ["Real <real@good.test> (<evil@bad.test>)", "real@good.test"],
  ["(<evil@bad.test> (nested \\) <x@bad.test>)) Real <real@good.test>", "real@good.test"],
  ["Real (a, <evil@bad.test>) <real@good.test>", "real@good.test"],
  ["real@good.test (Real Person)", "real@good.test"],
  ['"<evil@bad.test>" real@good.test', "real@good.test"],
  ["real@good.test", "real@good.test"],
  ["<evil@bad.test> <real@good.test>", "real@good.test"],
];

describe("the address a reply goes to", () => {
  it.each(TRICKS)("bareAddress reads %j as %s", (header, address) => {
    expect(bareAddress(header)).toBe(address);
  });

  it.each(['"unterminated <real@good.test>', "Real :( <real@good.test>", '5" Real <real@good.test>'])("bareAddress reads %j, where a quote or bracket is part of the name", (header) => {
    expect(bareAddress(header)).toBe("real@good.test");
  });

  it.each(['"<evil@bad.test>"', "(<evil@bad.test>)"])("finds no address in %j", (header) => {
    expect(bareAddress(header)).toBe("");
  });

  it.each(["From", "Reply-To"])("uses the unquoted address of %s", async (name) => {
    for (const [header, address] of TRICKS) {
      const r = await run("reply_draft", { [name]: header }, { reply_all: true });
      expect(r.result.to, header).toEqual([address]);
      expect(r.result.cc, header).toEqual([]);
      expect(strictAddresses(r.value("To")!), header).toEqual([address]);
    }
  });

  it("adds nothing from a comment in To or Cc on reply_all", async () => {
    const r = await run("reply_draft", { Cc: "Ann <ann@good.test> (x, <evil@bad.test>), owner@example.test" }, { reply_all: true });
    expect(r.result.cc).toEqual(["ann@good.test"]);
  });

  it("falls back to From when Reply-To holds no address", async () => {
    const r = await run("reply_draft", { "Reply-To": '"<evil@bad.test>"' });
    expect(r.result.to).toEqual(["bob@example.test"]);
  });

  it("refuses a sender with no address", async () => {
    await expect(run("reply_draft", { From: '"<evil@bad.test>"' })).rejects.toThrow("no address to reply to");
  });
});

const SEPARATORS = ["\u0080", "\u0085", "\u009f", "\u2028", "\u2029"];

describe("received subjects", () => {
  it.each(SEPARATORS)("drops %j on reply and forward", async (ch) => {
    expect((await run("reply_draft", { Subject: `Pl${ch}an` })).value("Subject")).toBe("Re: Plan");
    expect((await run("forward_draft", { Subject: `${ch}Fwd: Plan` })).value("Subject")).toBe("Fwd: Plan");
  });

  it.each(SEPARATORS)("still refuses %j in a subject the user gives", (ch) => {
    expect(() => buildMessage({ subject: `a${ch}b`, body: "" })).toThrow(/control character/);
  });

  it.each(["reply_draft", "forward_draft"] as const)("unfolds a folded subject on %s", async (tool) => {
    const r = await run(tool, { Subject: "Plan for\r\n the\r\n\tweek" });
    expect(r.value("Subject")).toBe(`${tool === "reply_draft" ? "Re" : "Fwd"}: Plan for the week`);
  });
});

describe("malformed message ids", () => {
  it.each(["garbage", "<>", "<bad id@x.test>", "<trunc", "trunc>"])("drops %j", (bad) => {
    expect(threadIds(`<first@x.test> ${bad} <last@x.test>`)).toBe("<first@x.test> <last@x.test>");
    expect(threadIds(`${bad} <first@x.test>`)).toBe("<first@x.test>");
    expect(threadIds(bad)).toBeUndefined();
  });

  it("writes a valid References header", async () => {
    const r = await run("reply_draft", { References: "garbage <first@x.test> <> <bad id@x.test> <trunc", "Message-ID": "<last@x.test>" });
    expect(r.value("References")).toBe("<first@x.test> <last@x.test>");
  });
});

describe("local parts that are not a dot-atom", () => {
  it.each(["a..b@c.test", ".a@c.test", "a.@c.test"])("refuses %s", (address) => {
    for (const written of [address, `Jo <${address}>`]) {
      expect(() => buildMessage({ to: [written], body: "" })).toThrow(/invalid address/);
      expect(() => recipient(written)).toThrow(/invalid address/);
    }
  });

  it("keeps single dots between atoms", () => {
    expect(() => buildMessage({ to: ["a.b.c@c.test"], body: "" })).not.toThrow();
    expect(recipient("a.b.c@c.test").emailAddress?.address).toBe("a.b.c@c.test");
  });
});
