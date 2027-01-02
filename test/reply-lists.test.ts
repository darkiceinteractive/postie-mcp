// Address lists as real mail has them, broken ones included: nobody may be lost from a reply or a changed draft without being named.
import { describe, expect, it, vi } from "vitest";
import { buildMessage, isAddrSpec } from "../src/mime";
import * as outlook from "../src/outlook-tools";
import { mailboxes, named } from "../src/tool-common";
import { TOOL_BY_NAME, type ToolCtx } from "../src/tools";
import * as zoho from "../src/zoho-tools";
import { ZohoError } from "../src/zoho-client";
import { strictAddresses } from "./strict-addresses";

const ME = "owner@example.test";
const EXCHANGE = "/O=EXCHANGELABS/OU=X/CN=RECIPIENTS/CN=";
type Headers = [string, string][];
type Reply = { to: string[]; cc: string[]; note?: string };

const lineOf = (raw: string, name: string) => atob(raw.replace(/-/g, "+").replace(/_/g, "/")).split("\r\n\r\n")[0].replace(/\r\n(?=[ \t])/g, "").split("\r\n").find((l) => l.startsWith(`${name}:`))?.slice(name.length + 1).trim() ?? "";

async function gmail(messages: { headers: Headers; labels?: string[] }[], reply_all = true): Promise<Reply> {
  const createDraft = vi.fn(async (_raw: string) => ({ id: "d1" }));
  const stored = messages.map((m, i) => ({ id: `m${i}`, threadId: "t1", labelIds: m.labels ?? ["INBOX"], payload: { headers: m.headers.map(([name, value]) => ({ name, value })) } }));
  const row = TOOL_BY_NAME.get("reply_draft")!;
  const ctx = { alias: "a", email: ME, provider: "google", gmail: { getThread: async () => ({ messages: stored }), createDraft } } as unknown as ToolCtx;
  const r = (await row.handler(ctx, row.input.parse({ account: "a", thread_id: "t1", body: "ok", reply_all }))) as Reply;
  const raw = createDraft.mock.calls[0][0];
  // What the result says is what the draft holds.
  expect(strictAddresses(lineOf(raw, "To"))).toEqual(r.to);
  expect(lineOf(raw, "Cc") ? strictAddresses(lineOf(raw, "Cc")) : []).toEqual(r.cc);
  return r;
}
const received = (over: Record<string, string> = {}): Headers => Object.entries({ From: "Bob <bob@x.test>", To: ME, Subject: "Plan", "Message-ID": "<1@x.test>", ...over });

async function gmailUpdate(headers: Headers, payload: object = { mimeType: "text/plain", body: { data: "eA" } }) {
  const updateDraft = vi.fn(async (_id: string, _raw: string) => ({ id: "d1" }));
  const row = TOOL_BY_NAME.get("update_draft")!;
  const message = { id: "m", threadId: "t", payload: { ...payload, headers: headers.map(([name, value]) => ({ name, value })) } };
  const ctx = { alias: "a", email: ME, provider: "google", gmail: { getDraft: async () => ({ message }), updateDraft } } as unknown as ToolCtx;
  await row.handler(ctx, row.input.parse({ account: "a", draft_id: "d1", body: "new" }));
  return (name: string) => lineOf(updateDraft.mock.calls[0][1], name);
}

type Person = { name?: string; address?: string };
type OutlookMail = { from?: Person; to?: Person[]; cc?: Person[]; folder?: string; rfc?: string };
const MS = { inbox: "in", archive: "ar", junkemail: "jk", deleteditems: "del", sentitems: "se", drafts: "dr" };
async function graph(messages: OutlookMail[], folders: Partial<typeof MS> = MS): Promise<Reply> {
  const wrap = (list: Person[] = []) => list.map((emailAddress) => ({ emailAddress }));
  let patched: any;
  const request = async (method: string, _path: string, opts?: { body?: any }) => {
    if (method === "GET") return { value: messages.map((m, i) => ({ id: `m${i}`, receivedDateTime: `2026-11-${10 + i}T09:00:00Z`, from: m.from && { emailAddress: m.from }, toRecipients: wrap(m.to), ccRecipients: wrap(m.cc), parentFolderId: m.folder ?? "in", internetMessageId: m.rfc ?? `<${i}@x.test>` })) };
    if (method === "PATCH") patched = opts!.body;
    return { id: "d1" };
  };
  const ctx = { alias: "a", email: ME, provider: "microsoft", graph: { folders: async () => folders, request } } as unknown as ToolCtx;
  const r = (await outlook.replyDraft(ctx, { thread_id: "t1", body: "ok", reply_all: true })) as Reply;
  const on = (list: { emailAddress: Person }[]) => list.map((x) => x.emailAddress.address);
  expect([on(patched.toRecipients), on(patched.ccRecipients)]).toEqual([r.to, r.cc]);
  return r;
}

type ZohoMail = { from?: string; to?: string; cc?: string; folder?: string };
const ZF = { inbox: "1", archive: "2", spam: "3", trash: "4", sent: "5", drafts: "6" };
async function zohoReply(messages: ZohoMail[], header: unknown = { headerContent: { From: ["x"] } }) {
  const calls: string[] = [];
  let posted: any;
  const request = async (_service: string, method: string, path: string, opts?: { body?: any }) => {
    calls.push(`${method} ${path}`);
    if (method === "POST") return (posted = opts!.body), { messageId: "999" };
    if (path.endsWith("/header")) {
      if (header instanceof Error) throw header;
      return header;
    }
    return messages.map((m, i) => ({ messageId: String(900 + i), folderId: m.folder ?? "1", threadId: "7", receivedTime: String(1000 + i), fromAddress: m.from, toAddress: m.to ?? "Not Provided", ccAddress: m.cc ?? "Not Provided" }));
  };
  const ctx = { alias: "a", email: ME, provider: "zoho", zoho: { folders: ZF, request } } as unknown as ToolCtx;
  const r = (await zoho.replyDraft(ctx, { thread_id: "7", body: "ok", reply_all: true })) as Reply;
  expect([posted.toAddress, posted.ccAddress ?? ""]).toEqual([r.to.join(","), r.cc.join(",")]);
  return { ...r, calls };
}

const LISTS: [what: string, list: string, read: string[], named: RegExp[]][] = [
  ["semicolons between people", "Jo <jo@x.test>; Mary <mary@y.test>", ["jo@x.test", "mary@y.test"], []],
  ["semicolons between bare addresses", "jo@x.test; mary@y.test;", ["jo@x.test", "mary@y.test"], []],
  ["a group and people after it", "Team: jo@x.test, Mary <mary@y.test>;, dan@y.test", ["jo@x.test", "mary@y.test", "dan@y.test"], []],
  ["a group with no comma after it", "Team: jo@x.test; Mary <mary@y.test>", ["jo@x.test", "mary@y.test"], []],
  ["a bracket that is never closed", "Carol <carol@x.test, Dan <dan@y.test>", ["dan@y.test"], [/carol@x\.test/]],
  ["a bracket that is never closed at the end", "Dan <dan@y.test>, Carol <carol@x.test", ["dan@y.test"], [/carol@x\.test/]],
  ["a bracket closed too late", "Carol <carol@x.test, dan@y.test>, jo@x.test", ["jo@x.test"], [/carol@x\.test/, /dan@y\.test/]],
  ["a sad smiley", "Jo :( <jo@x.test>, mary@y.test, dan@y.test", ["jo@x.test", "mary@y.test", "dan@y.test"], []],
  ["an inch sign", '5" Nails <jo@x.test>, mary@y.test', ["jo@x.test", "mary@y.test"], []],
  ["a quote that is never closed", '"Jo Smith <jo@x.test>, mary@y.test', ["jo@x.test", "mary@y.test"], []],
  ["a comma after a quote that is never closed", '"Smith, Jo <jo@x.test>, mary@y.test', ["jo@x.test", "mary@y.test"], [/Smith/]],
  ["text after the address in such an entry", '5" Nails <jo@x.test> extra, mary@y.test', ["mary@y.test"], [/jo@x\.test/]],
  // Two loose quotes look like one quoted name, so the person between them cannot be read, only named.
  ["two inch signs", '5" Nails <jo@x.test>, 6" Nails <mary@y.test>', ["mary@y.test"], [/jo@x\.test/]],
  ["a sad and a happy smiley", "Jo :( <jo@x.test>, Mary :) <mary@y.test>", ["mary@y.test"], [/jo@x\.test/]],
  ["two inch signs and no comma", '5" Nails <jo@x.test> 6" Nails <mary@y.test>', ["mary@y.test"], [/jo@x\.test/]],
  ["a loose quote after the address", 'Jo <jo@x.test> ", mary@y.test', ["jo@x.test", "mary@y.test"], [/"""/]],
  ["a missing comma", "Jo <jo@x.test> Mary <mary@y.test>", ["mary@y.test"], [/jo@x\.test/]],
  ["an address after the brackets", "Carol <carol@x.test> dan@x.test, jo@x.test", ["carol@x.test", "jo@x.test"], [/dan@x\.test/]],
  ["an address before a name", "jo@x.test Mary <mary@y.test>", ["mary@y.test"], [/jo@x\.test/]],
  ["two addresses with a space", "jo@x.test mary@y.test, dan@y.test", ["dan@y.test"], [/jo@x\.test mary@y\.test/]],
  ["names with no address", 'Sales Team, "The Boss", Jo <>, mary@y.test', ["mary@y.test"], [/Sales Team/, /The Boss/, /Jo <>/]],
  ["an Exchange address", `Jo <${EXCHANGE}jo>, mary@y.test`, ["mary@y.test"], [/Jo <\/O=EXCHANGELABS/]],
  ["letters outside ASCII", "jösé@x.test, mary@y.test", ["mary@y.test"], [/jösé@x\.test/]],
  ["an address with a quoted part", '"jo smith"@x.test, mary@y.test', ["mary@y.test"], [/jo smith/]],
  ["hidden recipients", "undisclosed-recipients:;", [], []],
  ["hidden recipients, not closed", "undisclosed-recipients:", [], []],
  ["the address as its own name", "'jo@x.test' <jo@x.test>, \"mary@y.test\" <mary@y.test>", ["jo@x.test", "mary@y.test"], []],
  ["comments", "jo@x.test (Jo, at work), (nobody), Mary (M) <mary@y.test>", ["jo@x.test", "mary@y.test"], []],
  ["a loose quote that pairs with a later one before a comment", '"Jo Smith <jo@x.test>, "(Ops) Mary" <mary@y.test>, dan@z.test', ["mary@y.test", "dan@z.test"], [/jo@x\.test/]],
  ["a loose quote before an empty name", '"Jo <jo@x.test>, "" <mary@y.test>', ["mary@y.test"], [/jo@x\.test/]],
  ["an old address in a comment with a comma", "Bob (was bob@old.test, now here) <jo@x.test>, Mary (mary@old.test, old) <mary@y.test>, Dan (Ops, dan@old.test) <dan@y.test>", ["jo@x.test", "mary@y.test", "dan@y.test"], []],
  ["a bare address between two smileys", "Dan :( , jo@x.test, Mary :) <mary@y.test>", ["mary@y.test"], [/jo@x\.test/]],
  ["an address in a closed quote beside an inch sign", '"Jo (jo@old.test)" <jo@x.test>, "Mary, mary@y.test" <mary@y.test>, 5" Nails <dan@y.test>', ["jo@x.test", "mary@y.test", "dan@y.test"], []],
  ["a name with a colon and no address", "mary@y.test, Jo Smith:", ["mary@y.test"], [/Jo Smith:/]],
];

describe("a Cc list in a received mail", () => {
  it.each(LISTS)("gives everyone or names them on Gmail: %s", async (_what, list, read, named) => {
    const r = await gmail([{ headers: received({ Cc: list }) }]);
    expect(r).toMatchObject({ to: ["bob@x.test"], cc: read });
    for (const text of named) expect(r.note).toMatch(text);
    if (!named.length) expect(r.note).toBeUndefined();
  });

  it.each(LISTS)("gives everyone or names them on Zoho Mail: %s", async (_what, list, read, named) => {
    const escaped = list.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    const r = await zohoReply([{ from: "bob@x.test", to: `&lt;${ME}&gt;`, cc: escaped }]);
    expect(r).toMatchObject({ to: ["bob@x.test"], cc: read });
    for (const text of named) expect(r.note).toMatch(text);
    if (!named.length) expect(r.note).toBeUndefined();
  });

  it("keeps people from every Cc header", async () => {
    const r = await gmail([{ headers: [...received(), ["Cc", '"Jo <jo@x.test>'], ["Cc", "mary@y.test"]] }]);
    expect(r.cc).toEqual(["jo@x.test", "mary@y.test"]);
  });

  it("says nothing about Cc people on a reply to the sender only", async () => {
    expect((await gmail([{ headers: received({ Cc: "Sales Team" }) }], false)).note).toBeUndefined();
  });

  it("cuts a long name in the note and never the list of people", async () => {
    const people = Array.from({ length: 60 }, (_, i) => `p${i}@y.test`);
    const long = `${"N".repeat(5000)} <${EXCHANGE}jo>`;
    const { note } = await gmail([{ headers: received({ Cc: [long, ...people.map((p, i) => `Person ${i} <${p}`), "last@y.test"].join(", ") }) }]);
    for (const p of people) expect(note).toContain(p);
    expect(note!.length).toBeLessThan(6000);
    const run = await gmail([{ headers: received({ Cc: people.join(" ") }) }]);
    for (const p of people) expect(run.note).toContain(p);
  });
});

describe("an address list with one damaged character", () => {
  // mulberry32, so that a failure can be repeated.
  const seeded = (seed: number) => () => {
    seed = (seed + 0x6d2b79f5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const NAMES = ["", "Jo", "Jo Smith", '"Smith, Jo"', '"Jo Smith"', '"(Ops) Jo"', '"Jo (Ops)"', '" Jo"', '"Jo "', '""', '", Jo"', '"Jo, "', '"; Jo;"', '"Jo :)"', "Jo :)", "1) Jo", '"Jo :("', '"5\\" Nails"', '"C:\\\\"', "Jo (Ops)", "(Ops) Jo", "Jo (Ops, night)", '"<Jo>"', '"Jo" (Ops)', '"Jo" "Smith"', '"Jo".Smith', "Team: Jo", "'Jo'", '"Jo: Smith"', '"@Jo"', '"("', '")"', '"\\""', '"<x@old.test>"', "Jo (was x@old.test, old)"];
  const DAMAGE = [...'",;:()<>\\@. a'];

  it("gives or names everyone", () => {
    const random = seeded(20261228);
    const pick = <T>(list: T[]) => list[Math.floor(random() * list.length)];
    const missing: string[] = [];
    const unusable = (value: string) => mailboxes(value).filter((m) => !isAddrSpec(m.address)).map((m) => m.text);
    for (let run = 0; run < 100_000; run++) {
      const people = Array.from({ length: 2 + Math.floor(random() * 3) }, (_, i) => `p${i}@h${i}.test`);
      const list = people.map((address) => {
        const name = pick(NAMES);
        return name ? `${name} <${address}>` : pick([address, `<${address}>`, `${address} (Jo)`]);
      }).join(pick([", ", ",", "; "]));
      if (unusable(list).length) missing.push(`a note for ${list}`);
      const at = Math.floor(random() * (list.length + 1));
      const value = list.slice(0, at) + pick(["", ...DAMAGE]) + list.slice(at + pick([0, 1]));
      const good = new Set(mailboxes(value).map((m) => m.address));
      const note = named(unusable(value));
      // "ap0@h0.test" is someone else.
      const there = value.split(/[^\w.@]+/);
      for (const address of people) if (there.includes(address) && !good.has(address) && !note.includes(address)) missing.push(`${address} in ${value}`);
    }
    expect(missing.slice(0, 10)).toEqual([]);
  });
});

describe("a sender whose name has a loose quote or bracket", () => {
  it.each(["Bob :( <bob@x.test>", '5" Nails <bob@x.test>', '"Bob <bob@x.test>', "Bob (work <bob@x.test>"])("is answered: %s", async (From) => {
    expect(await gmail([{ headers: received({ From }) }])).toMatchObject({ to: ["bob@x.test"], cc: [] });
  });

  it("is not looked for in a closed quote or comment", async () => {
    for (const From of ['"Bob <evil@bad.test>"', "(<evil@bad.test>)", "Bob (( <evil@bad.test> ) and ) (x)"]) await expect(gmail([{ headers: received({ From }) }])).rejects.toThrow(/no address to reply to/);
    expect((await gmail([{ headers: received({ From: 'Bob :( "a, <evil@bad.test>" (b, <evil@bad.test>) <bob@x.test>' }) }])).to).toEqual(["bob@x.test"]);
  });
});

describe("a draft that is changed on Gmail", () => {
  const draft = (over: Record<string, string>): Headers => Object.entries({ From: ME, To: "bob@x.test", Subject: "Plan", ...over });

  it("keeps names with a loose quote or bracket, and everyone after them", async () => {
    const line = await gmailUpdate(draft({ To: 'Bob :( <bob@x.test>, 5" Nails <jo@x.test>, mary@y.test', Cc: "Carol (CJ) <carol@x.test>; dan@y.test" }));
    expect(line("To")).toBe('"Bob :(" <bob@x.test>, "5\\" Nails" <jo@x.test>, mary@y.test');
    expect(strictAddresses(line("Cc"))).toEqual(["carol@x.test", "dan@y.test"]);
  });

  it("keeps a name with an old address in a comment", async () => {
    const line = await gmailUpdate(draft({ To: "Bob (was bob@old.test, now here) <bob@x.test>" }));
    expect(strictAddresses(line("To"))).toEqual(["bob@x.test"]);
  });

  it.each(['"Jo <jo@x.test>, "" <mary@y.test>', "Carol <carol@x.test> dan@x.test", "Jo <jo@x.test> Mary <mary@y.test>", '5" Nails <jo@x.test>, 6" Nails <mary@y.test>', "Carol <carol@x.test, Dan <dan@y.test>", "Sales Team, mary@y.test"])("is refused rather than lose someone from %s", async (To) => {
    await expect(gmailUpdate(draft({ To }))).rejects.toThrow(/This draft has a recipient that cannot be read: "/);
  });

  it("is refused when a text file without a name is attached", async () => {
    const part = (value: string) => ({ mimeType: "multipart/mixed", parts: [{ mimeType: "text/plain", body: { data: "eA" } }, { mimeType: "text/plain", filename: "", headers: [{ name: "content-disposition", value }], body: { data: "eA" } }] });
    await expect(gmailUpdate(draft({}), part("attachment"))).rejects.toThrow(/attached or inline file/);
    await expect(gmailUpdate(draft({}), part(' Attachment; size="3"'))).rejects.toThrow(/attached or inline file/);
    await expect(gmailUpdate(draft({}), part("inline"))).resolves.toBeDefined();
  });
});

describe("a Zoho draft with a recipient that cannot be read", () => {
  it.each(["updateDraft", "sendDraft"] as const)("is refused by %s", async (tool) => {
    const request = vi.fn(async (_s: string, _m: string, path: string) => (path.endsWith("/details") ? { toAddress: "&lt;jo@x.test&gt; Mary &lt;mary@y.test&gt;" } : path.endsWith("/header") ? { headerContent: {} } : {}));
    const ctx = { alias: "a", email: ME, provider: "zoho", zoho: { folders: ZF, request } } as unknown as ToolCtx;
    await expect(zoho[tool](ctx, { draft_id: "6_1", body: "x" })).rejects.toThrow(/This draft has a recipient that cannot be read: "<jo@x\.test>"/);
    expect(request.mock.calls.every((c) => c[1] === "GET")).toBe(true);
  });
});

describe("a Zoho draft that is given new recipients", () => {
  const unread = "&lt;jo@x.test&gt; Mary &lt;mary@y.test&gt;";
  async function update(details: object, change: object, bcc?: string) {
    let posted: any;
    const request = async (_s: string, method: string, path: string, opts?: { body?: any }) => {
      if (path.endsWith("/details")) return details;
      if (path.endsWith("/header")) return { headerContent: bcc ? { Bcc: [bcc] } : {} };
      if (method === "POST") return (posted = opts!.body), { messageId: "2" };
      return {};
    };
    const ctx = { alias: "a", email: ME, provider: "zoho", zoho: { folders: ZF, request } } as unknown as ToolCtx;
    await zoho.updateDraft(ctx, { draft_id: "6_1", body: "x", ...change });
    return posted;
  }

  it("does not need the ones that are replaced", async () => {
    expect((await update({ toAddress: unread, ccAddress: "dan@y.test" }, { to: ["new@x.test"] }))).toMatchObject({ toAddress: "new@x.test", ccAddress: "dan@y.test" });
    expect((await update({ toAddress: "bob@x.test", ccAddress: unread }, { cc: ["new@x.test"] }))).toMatchObject({ toAddress: "bob@x.test", ccAddress: "new@x.test" });
    expect((await update({ toAddress: "bob@x.test" }, { bcc: ["new@x.test"] }, "<jo@x.test> Mary <mary@y.test>"))).toMatchObject({ bccAddress: "new@x.test" });
  });

  it("is refused when another list cannot be read", async () => {
    await expect(update({ toAddress: "bob@x.test", ccAddress: unread }, { to: ["new@x.test"] })).rejects.toThrow(/cannot be read: "<jo@x\.test>"/);
  });
});

describe("mail the owner sent", () => {
  it("counts as the owner's on Gmail when it was also received", async () => {
    const alias = { labels: ["SENT", "INBOX"], headers: received({ From: "Me <sales@brand.test>", To: "bob@x.test", Cc: ME }) };
    expect(await gmail([{ headers: received({ To: "sales@brand.test" }) }, alias])).toMatchObject({ to: ["bob@x.test"], cc: [] });
  });

  const OWNER = { name: "Owner", address: `${EXCHANGE}owner` };
  it("counts as the owner's in Sent Items when it has an Exchange address", async () => {
    expect(await graph([{ from: OWNER, to: [{ address: "bob@x.test" }], folder: "se" }])).toMatchObject({ to: ["bob@x.test"], cc: [] });
  });

  it("counts as the owner's in the copy that came to the Inbox", async () => {
    const sent = { from: { address: "sales@brand.test" }, to: [{ address: "bob@x.test" }], cc: [{ address: ME }], rfc: "<same@x.test>" };
    expect(await graph([{ ...sent, folder: "se" }, sent])).toMatchObject({ to: ["bob@x.test"], cc: [] });
  });

  it("is a note to self when only the owner is on it", async () => {
    expect(await graph([{ from: OWNER, to: [{ address: ME }], folder: "se" }])).toMatchObject({ to: [ME], cc: [] });
  });

  it("does not make its sender's address the owner's", async () => {
    const boss = { name: "Boss", address: `${EXCHANGE}BOSS` };
    const eve = { name: "Eve", address: "eve@x.test" };
    const onBehalf = { from: boss, to: [{ address: "bob@x.test" }], folder: "se" };
    expect(await graph([onBehalf, { from: boss, to: [{ address: ME }], cc: [eve] }])).toMatchObject({ to: [boss.address], cc: ["eve@x.test"] });
    expect(await graph([onBehalf, { from: eve, to: [{ address: ME }], cc: [boss] }])).toMatchObject({ to: ["eve@x.test"], cc: [boss.address] });
  });

  it("says so when Sent Items could not be read", async () => {
    const r = await graph([{ from: { address: "bob@x.test" }, to: [{ address: ME }] }], { ...MS, sentitems: "" });
    expect(r.note).toMatch(/Could not check Sent Items/);
  });
});

describe("an Outlook recipient without an address", () => {
  it("is named", async () => {
    const r = await graph([{ from: { address: "bob@x.test" }, to: [{ address: ME }], cc: [{ name: "Jo", address: `${EXCHANGE}jo` }, { name: "Sales Team" }, { name: "Mary", address: "" }, { name: "Fax", address: "FAX:123" }] }]);
    expect(r).toMatchObject({ to: ["bob@x.test"], cc: [`${EXCHANGE}jo`] });
    for (const name of ["Sales Team", "Mary", "Fax"]) expect(r.note).toContain(name);
    expect(r.note).not.toContain("Jo");
  });
});

describe("the reply address of a Zoho mail", () => {
  const mail = [{ from: "noreply@shop.test", to: `&lt;${ME}&gt;` }];
  it.each([
    ["a list", { "Reply-To": ["Help <help@shop.test>"], From: ["x"] }, ["help@shop.test"]],
    ["several values and another case", { "reply-to": ["Help <help@shop.test>", "\r\n\tJo\r\n\t<jo@shop.test>"], From: ["x"] }, ["help@shop.test", "jo@shop.test"]],
    ["escaped brackets, as in a listing", { "Reply-To": ["Help &lt;help@shop.test&gt;"], From: ["x"] }, ["help@shop.test"]],
    ["no reply address", { From: ["x"] }, ["noreply@shop.test"]],
  ])("comes from the headers of the message that is answered: %s", async (_what, headerContent, to) => {
    const r = await zohoReply(mail, { headerContent });
    expect(r.to).toEqual(to);
    expect(r.note).toBeUndefined();
    expect(r.calls).toEqual(["GET messages/view", "GET folders/1/messages/900/header", "POST messages/900"]);
  });

  it.each([["a refusal", new ZohoError(403, "no")], ["a lost answer", new TypeError("lost")], ["an empty answer", {}], ["no headers", { headerContent: {} }]])("falls back to the sender and says so after %s", async (_what, header) => {
    const r = await zohoReply(mail, header);
    expect(r.to).toEqual(["noreply@shop.test"]);
    expect(r.note).toMatch(/reply address.*could not be checked/i);
  });

  it("is read once for the owner's own mail", async () => {
    expect((await zohoReply([{ from: ME, to: "&lt;bob@x.test&gt;", folder: "5" }])).calls).toHaveLength(3);
  });

  it("is read for a few notes to self at most", async () => {
    const note = { from: ME, to: ME, folder: "1" };
    expect((await zohoReply(Array.from({ length: 30 }, () => note))).calls.length).toBeLessThanOrEqual(8);
  });
});

describe("text built to be slow to read", () => {
  // Well above what linear work needs, and far below the seconds that quadratic work takes.
  const LIMIT = 1500;
  const n = 400_000;
  const quick = async (run: () => unknown) => {
    const start = performance.now();
    await run();
    expect(performance.now() - start).toBeLessThan(LIMIT);
  };
  const HEADERS: [string, string][] = [
    ["colons after an address", `${"a".repeat(n)}@${":".repeat(n)}`], ["colons", ":".repeat(n)], ["names and colons", "x:".repeat(n)], ["groups", "g:;,".repeat(n / 4)],
    ["open quotes", '"\\'.repeat(n)], ["escaped quotes", `"${'\\"'.repeat(n)}`], ["open comments", "(".repeat(n)], ["comments", "()".repeat(n)], ["open comments with commas", "(,".repeat(n)],
    ["open brackets", "<".repeat(n)], ["open brackets with commas", "<a,".repeat(n / 2)], ["brackets with quotes", '<(")'.repeat(n / 4)], ["spaces", `a${" ".repeat(n)}b`], ["quote marks", `${"'".repeat(n)}a@b ${"'".repeat(n)}x`],
    ["semicolons", "g:;(x)".repeat(n / 4)], ["addresses in a comment", `(${"a@b,".repeat(n)})`], ["addresses in loose quotes", `a"${"a@b,".repeat(n)}"a`], ["words", "aa ".repeat(n / 2)],
  ];
  it.each(HEADERS)("reads a Gmail header of %s", (_what, Cc) => quick(() => gmail([{ headers: received({ Cc }) }])));
  it.each([["spaces", `a${" ".repeat(n)}b`], ["quotes", '"'.repeat(n)]])("reads a Zoho address field of %s", (_what, to) =>
    quick(() => zoho.getThread({ alias: "a", email: ME, provider: "zoho", zoho: { folders: ZF, request: async (_s: string, _m: string, p: string) => (p === "messages/view" ? [{ messageId: "9", folderId: "1", threadId: "7", receivedTime: "1", toAddress: to }] : { content: "x" }) } } as unknown as ToolCtx, { thread_id: "7", max_body_chars: 8000 })));

  it.each([`a${'"'.repeat(n)}b@x.test`, `a${"()".repeat(n)}b@x.test`, `a${" ".repeat(n)}b@x.test`, `a${" ".repeat(n)}<b@x.test>`])("refuses an address of that size", (value) =>
    quick(async () => {
      expect(() => buildMessage({ to: [value], body: "" })).toThrow();
      expect(() => outlook.recipient(value)).toThrow();
      await gmailUpdate([["From", ME], ["To", value], ["Subject", "x"]]).catch((e) => expect(e.message).toBeTruthy());
    }));
});
