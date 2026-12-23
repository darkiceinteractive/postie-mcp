import { describe, expect, it, vi } from "vitest";
import { TOOL_BY_NAME, type ToolCtx } from "../src/tools";

type Header = { name: string; value: string };
const thread = (messageId: string, references = "", subject = "Plan"): Header[] => [
  { name: "From", value: "Bob <bob@example.test>" },
  { name: "To", value: "owner@example.test" },
  { name: "Subject", value: subject },
  { name: "Message-ID", value: messageId },
  { name: "References", value: references },
];

async function reply(headers: Header[]) {
  const createDraft = vi.fn(async (_raw: string, _threadId?: string) => ({ id: "d1" }));
  const gmail = { getThread: async () => ({ messages: [{ id: "m1", threadId: "t1", payload: { headers } }] }), createDraft };
  const row = TOOL_BY_NAME.get("reply_draft")!;
  const ctx = { alias: "a", email: "owner@example.test", provider: "google", gmail } as unknown as ToolCtx;
  await row.handler(ctx, row.input.parse({ account: "a", thread_id: "t1", body: "ok" }));
  const block = atob(createDraft.mock.calls[0][0].replace(/-/g, "+").replace(/_/g, "/")).split("\r\n\r\n")[0];
  for (const line of block.split("\r\n")) expect(line.length).toBeLessThanOrEqual(998);
  const value = (name: string) => block.replace(/\r\n(?=[ \t])/g, "").split("\r\n").find((l) => l.startsWith(`${name}:`))?.slice(name.length + 1).trim();
  return { value, ids: (name: string) => value(name)?.split(/ +/) };
}

// 76 characters, the length Exchange Online gives a Message-ID.
const exchangeId = (i: number) => `<SY4P282MB${String(i).padStart(26, "0")}@SY4P282MB0000.AUSP282.PROD.EXAMPLE.TEST>`;
const chain = (n: number) => Array.from({ length: n }, (_, i) => exchangeId(i));
const LAST = "<last@example.test>";

describe("reply_draft on a long thread", () => {
  it("keeps every id while they fit", async () => {
    const r = await reply(thread(LAST, chain(200).join(" ")));
    expect(r.ids("References")).toEqual([...chain(200), LAST]);
    expect(r.value("In-Reply-To")).toBe(LAST);
  });

  it("keeps the first id and as many of the newest as fit", async () => {
    const all = [...chain(2000), LAST];
    const ids = (await reply(thread(LAST, chain(2000).join(" ")))).ids("References")!;
    expect(ids[0]).toBe(all[0]);
    expect(ids.slice(1)).toEqual(all.slice(-(ids.length - 1)));
    const length = ids.join(" ").length;
    expect(length).toBeLessThanOrEqual(16_384);
    expect(length + exchangeId(0).length + 1).toBeGreaterThan(16_384);
  });

  it("separates ids that touch, so the header can fold", async () => {
    const r = await reply(thread(LAST, chain(100).join("")));
    expect(r.ids("References")).toEqual([...chain(100), LAST]);
  });

  it("reads ids from a folded header", async () => {
    const r = await reply(thread(LAST, chain(3).join("\r\n\t"), "Plan for\r\n the week"));
    expect(r.ids("References")).toEqual([...chain(3), LAST]);
    expect(r.value("Subject")).toBe("Re: Plan for the week");
  });
});

describe("reply_draft to a message with an id that cannot be sent back", () => {
  it.each(["<é@example.test>", "<a\u0001b@example.test>", "<a\u0085b@example.test>", `<${"i".repeat(1200)}@example.test>`])("drops %j from among good ones", async (bad) => {
    const r = await reply(thread(LAST, `${exchangeId(1)} ${bad} ${exchangeId(2)}`));
    expect(r.ids("References")).toEqual([exchangeId(1), exchangeId(2), LAST]);
    expect(r.value("In-Reply-To")).toBe(LAST);
    const own = await reply(thread(bad, exchangeId(1)));
    expect(own.value("In-Reply-To")).toBeUndefined();
    expect(own.ids("References")).toEqual([exchangeId(1)]);
  });

  it("writes neither header when no id is left", async () => {
    const r = await reply(thread("<é@example.test>"));
    expect(r.value("In-Reply-To")).toBeUndefined();
    expect(r.value("References")).toBeUndefined();
  });
});
