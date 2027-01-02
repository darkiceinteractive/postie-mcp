// Gmail style search text on Outlook and Zoho: the same question is asked, or the search is refused with what to do instead.
import { describe, expect, it } from "vitest";
import { GraphError } from "../src/graph";
import * as outlook from "../src/outlook-tools";
import { TOOL_BY_NAME, type ToolCtx } from "../src/tools";
import * as zoho from "../src/zoho-tools";
import { msMessage, outlookSearch } from "./fake-microsoft";
import { zohoMessage } from "./fake-zoho";

const ME = "owner@example.test";
const MS = { inbox: "in", archive: "ar", junkemail: "jk", deleteditems: "del", sentitems: "se", drafts: "dr" };
const CATEGORIES = ["Work", "Home", "Tax 2026", "to_do"];
const mail = (id: string, categories: string[], folder = "in") => ({ id, conversationId: id, categories, parentFolderId: folder, receivedDateTime: "2026-12-01T00:00:00Z" });
async function graph(query: string, value: object[] = [], folders: Partial<typeof MS> = MS) {
  const sent: { path: string; $search?: string; $filter?: string }[] = [];
  const request = async (_m: string, path: string, opts?: { query: object }) => {
    if (path === "outlook/masterCategories") return { value: CATEGORIES.map((displayName) => ({ displayName })) };
    return sent.push({ path, ...opts!.query }), { value };
  };
  const ctx = { alias: "a", email: ME, provider: "microsoft", graph: { folders: async () => folders, request } } as unknown as ToolCtx;
  const r = await outlook.search(ctx, { query, max_results: 10, include_spam_trash: false });
  return { path: sent[0].path, search: sent[0].$search, filter: sent[0].$filter, ids: r.threads.map((t) => t.thread_id), note: r.note };
}
const ZF = { inbox: "1", archive: "2", spam: "3", trash: "4", sent: "5", drafts: "6" };
async function zohoSearch(query: string, value: object[] = []) {
  const sent: { path: string; query: Record<string, unknown> }[] = [];
  const request = async (_s: string, _m: string, path: string, opts?: { query: Record<string, unknown> }) => {
    if (path === "labels") return [{ labelId: "11", displayName: "work" }, { labelId: "12", displayName: "Tax 2026" }, { labelId: "13", displayName: "to_do" }];
    sent.push({ path, query: opts!.query });
    return value;
  };
  const ctx = { alias: "a", email: ME, provider: "zoho", zoho: { folders: ZF, request } } as unknown as ToolCtx;
  const r = await zoho.search(ctx, { query, max_results: 10, include_spam_trash: false });
  return { path: sent[0].path, key: sent[0].query.searchKey, view: sent[0].query, ids: r.threads.map((t) => t.thread_id), note: r.note };
}

describe("conditions given twice", () => {
  it("keep the later of two after and the earlier of two before", async () => {
    const recent = (await graph("newer_than:7d")).filter!.slice(0, 40);
    expect((await graph("newer_than:7d after:2020/01/01")).filter).toContain(recent);
    expect((await graph("after:2020/01/01 newer_than:7d")).filter).toContain(recent);
    expect((await graph("before:2026/03/01 older:2026/02/01 after:2026/01/01 after:2026/01/05")).filter).toBe("receivedDateTime ge 2026-01-05T00:00:00Z and receivedDateTime lt 2026-02-01T00:00:00Z");
    expect((await zohoSearch("before:2026/03/01 before:2026/02/01 after:2026/01/01 after:2026/01/05")).key).toBe("fromDate:04-Jan-2026::toDate:01-Feb-2026");
  });

  it("match every label on Outlook, and are refused on Zoho Mail", async () => {
    expect((await graph("label:work label:home", [mail("both", ["Home", "Work"]), mail("one", ["home"])])).ids).toEqual(["both"]);
    await expect(zohoSearch("label:work label:home")).rejects.toThrow(/one label at a time/);
  });

  it.each(["in:inbox in:sent invoice", "is:unread is:read"])("are refused when they are at odds: %s", async (query) => {
    for (const run of [graph, zohoSearch]) await expect(run(query)).rejects.toThrow(/Search for each on its own/);
  });
});

describe("OR and brackets", () => {
  it.each(["label:work OR label:home", "from:alice OR is:unread", "is:unread OR invoice", "invoice | in:sent", "OR invoice", "invoice OR"])("refuses %s", async (query) => {
    for (const run of [graph, zohoSearch]) await expect(run(query)).rejects.toThrow(/Search for each part on its own/);
  });

  it.each(["(is:unread from:alice)", "(invoice label:work)", "-(is:unread)", "{from:alice from:bob}", "a AROUND 5 b"])("refuses %s", async (query) => {
    for (const run of [graph, zohoSearch]) await expect(run(query)).rejects.toThrow(/not available|brackets/);
  });

  it("binds OR to the words beside it, as Gmail does", async () => {
    expect((await graph("invoice OR receipt")).search).toBe('"invoice OR receipt"');
    expect((await graph("from:alice invoice OR receipt is:unread")).search).toBe('"from:alice AND (invoice OR receipt)"');
    expect((await graph('invoice | (tax bill) OR "due now" from:bob')).search).toBe('"(invoice OR (tax AND bill) OR \\"due now\\") AND from:bob"');
    expect((await graph('has:attachment (receipt OR invoice OR "tax invoice") after:2026/07/01 before:2026/08/01')).search)
      .toBe('"hasAttachments:true AND (receipt OR invoice OR \\"tax invoice\\") AND received>=2026-06-30 AND received<2026-08-02"');
    expect((await graph("(tax bill OR invoice)")).search).toBe('"tax AND (bill OR invoice)"');
    expect((await graph("invoice OR receipt newer:2026/07/01")).search).toBe('"(invoice OR receipt) AND received>=2026-06-30"');
    expect((await graph("-(tax bill) -draft from:(alice OR bob) subject:(tax bill)")).search).toBe('"(-tax OR -bill) AND -draft AND (from:alice OR from:bob) AND (subject:tax AND subject:bill)"');
  });

  it("says what to write instead of brackets on Zoho Mail", async () => {
    await expect(zohoSearch("(receipt OR invoice)")).rejects.toThrow(/OR searches are not available for Zoho.*each part on its own/);
    await expect(zohoSearch("-(receipt invoice)")).rejects.toThrow(/Excluding words is not available for Zoho/);
  });

  it("leaves brackets out on Zoho Mail where they change nothing", async () => {
    expect((await zohoSearch("call(back)")).key).toBe("entire:call(back)");
    expect((await zohoSearch("from:alice (b)")).key).toBe("sender:alice::entire:b");
    expect((await zohoSearch("subject:(a b) from:(alice)")).key).toBe("subject:a::subject:b::sender:alice");
  });
});

describe("excluding a group on Outlook", () => {
  const say = (id: string, subject: string) => msMessage({ id, conv: id, from: "bob@x.test", to: ME, subject, body: "" });
  const box = [say("t", "tax"), say("b", "bill"), say("tb", "tax bill"), say("r", "rent")];
  it.each([
    ["-(tax bill)", "-tax OR -bill", ["t", "b", "r"]],
    ["-(tax OR bill)", "-tax AND -bill", ["r"]],
    ["-subject:(tax OR bill)", "-subject:tax AND -subject:bill", ["r"]],
    ["from:bob -(tax bill)", "from:bob AND (-tax OR -bill)", ["t", "b", "r"]],
    ["-(tax -bill)", "-tax OR bill", ["b", "tb", "r"]],
    ["-(rent OR (tax bill))", "-rent AND (-tax OR -bill)", ["t", "b"]],
    ["-(tax)", "-tax", ["b", "r"]],
  ])("is written word by word, because Outlook finds nothing for a group with a minus: %s", async (query, text, ids) => {
    const search = (await graph(query)).search!.slice(1, -1);
    expect(search).toBe(text);
    expect(box.filter(outlookSearch(search)!).map((m) => m.id)).toEqual(ids);
  });
});

describe("AND", () => {
  it("is written out for Outlook, which reads a repeated condition as OR", async () => {
    expect((await graph("subject:tax subject:bill")).search).toBe('"subject:tax AND subject:bill"');
    expect((await graph('invoice from:alice "due now"')).search).toBe('"invoice AND from:alice AND \\"due now\\""');
  });

  it("finds the mail that meets both conditions", async () => {
    const say = (id: string, subject: string) => msMessage({ id, conv: id, from: "bob@x.test", to: ME, subject, body: "" });
    const box = [say("t", "tax"), say("b", "bill"), say("tb", "tax bill")];
    const search = (await graph("subject:tax subject:bill")).search!.slice(1, -1);
    expect(box.filter(outlookSearch(search)!).map((m) => m.id)).toEqual(["tb"]);
  });

  it("means the same as leaving it out", async () => {
    expect((await graph("from:alice AND is:unread")).search).toBe('"from:alice"');
    expect((await graph("from:alice AND subject:tax")).search).toBe('"from:alice AND subject:tax"');
    expect((await graph("a AND b OR c")).search).toBe('"a AND (b OR c)"');
    expect(await graph("is:unread AND in:inbox")).toMatchObject({ path: "mailFolders/inbox/messages", search: undefined, filter: expect.stringMatching(/isRead eq false$/) });
    expect((await zohoSearch("from:alice AND subject:tax AND in:inbox")).key).toBe("in:Inbox::sender:alice::subject:tax");
    expect((await zohoSearch("is:unread AND in:inbox")).view).toMatchObject({ folderId: "1", status: "unread" });
  });
});

describe("a title used as search words", () => {
  it.each([
    ["Review - Q3", "Review AND Q3", ["Review", "Q3"]],
    ["Review \u2013 Q3 & Q4", "Review AND Q3 AND Q4", ["Review", "Q3", "Q4"]],
    ["Review (draft)", "Review AND draft", ["Review", "draft"]],
    ["Plan (v2 final)", "Plan AND (v2 AND final)", ["Plan", "v2", "final"]],
    ["Smile :) all", "Smile AND all", ["Smile", "all"]],
    ["Smile :( all", "Smile AND all", ["Smile", "all"]],
    ["1) Scope", "1 AND Scope", ["1", "Scope"]],
    ["Weekly: planning", "Weekly AND planning", ["Weekly", "planning"]],
    ["Bob 1:1", 'Bob AND \\"1:1\\"', ["Bob", "1:1"]],
    ["Do NOT miss", 'Do AND \\"NOT\\" AND miss', ["Do", "NOT", "miss"]],
    ['5" pipe', "5 AND pipe", ["5", "pipe"]],
    ["\u{1F4C5} Sync", "\u{1F4C5} AND Sync", ["\u{1F4C5}", "Sync"]],
  ])("is searched word by word: %s", async (query, outlookText, zohoWords) => {
    expect((await graph(query)).search).toBe(`"${outlookText}"`);
    expect((await zohoSearch(query)).key).toBe(zohoWords.map((w) => `entire:${w}`).join("::"));
  });

  it.each(["-", "( )", "AND", ":)"])("is refused when it has no word: %s", async (query) => {
    for (const run of [graph, zohoSearch]) await expect(run(query)).rejects.toThrow(/no word to search for/);
  });
});

describe("dates beside search words on Outlook", () => {
  it("go into the search a day wider, and are kept exact on the results", async () => {
    const at = (id: string, receivedDateTime: string) => ({ ...mail(id, []), receivedDateTime });
    const r = await graph("invoice after:2026/07/01 before:2026/08/01", [at("late", "2026-08-01T00:00:00Z"), at("in", "2026-07-31T23:59:59Z"), at("early", "2026-06-30T23:59:59Z")]);
    expect(r.search).toBe('"invoice AND received>=2026-06-30 AND received<2026-08-02"');
    expect(r.ids).toEqual(["in"]);
    const day = (n: number) => new Date(Date.now() - n * 86_400_000).toISOString().slice(0, 10);
    expect((await graph("invoice newer_than:7d")).search).toBe(`"invoice AND received>=${day(8)}"`);
    expect((await graph("invoice older_than:7d")).search).toBe(`"invoice AND received<${day(5)}"`);
    expect((await graph("invoice after:1960/01/01 before:9999/12/31")).search).toBe('"invoice"');
  });

  const pages = (query: string, value: (page: number) => object[], last = Infinity) => {
    let page = 0;
    const request = async () => ({ value: value(++page), ...(page < last ? { "@odata.nextLink": "https://graph.test/v1.0/me/messages?$skip=50" } : {}) });
    const ctx = { alias: "a", email: ME, provider: "microsoft", graph: { folders: async () => MS, request } } as unknown as ToolCtx;
    return outlook.search(ctx, { query, max_results: 5, include_spam_trash: false });
  };
  it.each(["invoice is:unread", "invoice after:2026/07/01"])("follow further pages and say when mail may be missing: %s", async (query) => {
    const read = { ...mail("r", []), isRead: true, receivedDateTime: "2026-06-30T12:00:00Z" };
    const hit = { ...mail("hit", []), isRead: false };
    expect(await pages(query, (page) => (page === 3 ? [hit] : [read]), 3)).toEqual({ account: "a", threads: [expect.objectContaining({ thread_id: "hit" })] });
    expect(await pages(query, () => [read])).toMatchObject({ threads: [], more: true, note: expect.stringMatching(/Older messages were not checked/) });
  });

  it("say so when the first page held only mail that is left out", async () => {
    expect(await pages("invoice", () => [mail("j", [], "jk")])).toMatchObject({ threads: [], more: true, note: expect.stringMatching(/Older messages were not checked/) });
  });
});

describe("labels", () => {
  const SYSTEM: [string, string][] = [["INBOX", "in:inbox"], ["UNREAD", "is:unread"], ["STARRED", "is:starred"], ["SENT", "in:sent"], ["DRAFT", "in:drafts"], ["SPAM", "in:spam"], ["TRASH", "in:trash"]];
  it.each(SYSTEM)("label:%s means %s", async (name, same) => {
    const box = [{ ...mail("a", []), isRead: false, flag: { flagStatus: "flagged" } }];
    for (const label of [`label:${name}`, `label:${name.toLowerCase()}`, `label:"${name}"`]) {
      const plain = (r: object) => JSON.stringify(r).replace(/T[\d:]+Z/g, "");
      expect(plain(await graph(label, box))).toBe(plain(await graph(same, box)));
      expect(await zohoSearch(label)).toEqual(await zohoSearch(same));
    }
  });

  it.each(["label:tax-2026", "label:Tax_2026", 'label:"tax 2026"', "label: TAX-2026"])("%s finds the label Tax 2026", async (query) => {
    expect((await graph(query, [mail("t", ["Tax 2026"]), mail("x", ["Tax"])])).ids).toEqual(["t"]);
    expect((await zohoSearch(query)).view).toMatchObject({ labelid: "12" });
  });

  it("that no mail has gives an empty list, and one that does not exist is refused by name", async () => {
    expect((await graph("label:to-do")).ids).toEqual([]);
    for (const run of [graph, zohoSearch]) await expect(run("label:nope")).rejects.toThrow(/no label "nope"/);
    await expect(graph("label:work label:nope", [mail("w", ["Work"])])).rejects.toThrow(/no label "nope"/);
    for (const run of [graph, zohoSearch]) {
      await expect(run("label:constructor")).rejects.toThrow(/no label "constructor"/);
      await expect(run("in:constructor")).rejects.toThrow(/not available/);
    }
  });

  it("are searched when the list of labels cannot be read, and the result says so", async () => {
    const run = async (budget: number, list: () => Promise<object>) => {
      const paths: string[] = [];
      const request = async (_m: string, path: string) => (paths.push(path), path === "outlook/masterCategories" ? list() : { value: [] });
      const ctx = { alias: "a", email: ME, provider: "microsoft", callBudget: budget, graph: { folders: async () => MS, request } } as unknown as ToolCtx;
      return { ...(await outlook.search(ctx, { query: "label:work", max_results: 5, include_spam_trash: false })), paths };
    };
    const refused = await run(9, async () => Promise.reject(new GraphError(403, "no")));
    expect(refused).toMatchObject({ threads: [], note: expect.stringMatching(/check that the label exists/) });
    expect(await run(2, async () => ({}))).toMatchObject({ paths: ["messages"], note: refused.note });
  });
});

describe("words that touch", () => {
  it("keeps a quoted phrase apart from the word beside it", async () => {
    expect((await graph('"invoice"OR"receipt"')).search).toBe('"\\"invoice\\" OR \\"receipt\\""');
    expect((await graph('"tax bill"-draft')).search).toBe('"\\"tax bill\\" AND -draft"');
    expect((await graph("(tax)OR(bill)")).search).toBe('"tax OR bill"');
    expect((await graph('"invoice"OR-"tax bill"')).search).toBe('"\\"invoice\\" OR -\\"tax bill\\""');
    expect((await graph('"invoice"|receipt')).search).toBe('"\\"invoice\\" OR receipt"');
    expect((await graph('from:alice-"tax bill"')).search).toBe('"from:alice- AND \\"tax bill\\""');
    await expect(graph('from:{"alice" bob}')).rejects.toThrow(/Curly brackets/);
    expect((await graph('from:"alice b"subject:tax')).search).toBe('"from:\\"alice b\\" AND subject:tax"');
  });
});

describe("a space after the colon", () => {
  it("does not split the condition from its value", async () => {
    expect((await graph("from: alice")).search).toBe('"from:alice"');
    expect((await graph("from: (alice OR bob)")).search).toBe('"from:alice OR from:bob"');
    expect((await graph('subject: "tax bill" in: sent')).search).toBe('"subject:\\"tax bill\\""');
    expect((await zohoSearch("from: alice subject: invoice")).key).toBe("sender:alice::subject:invoice");
    expect((await graph("label: work", [mail("w", ["work"]), mail("x", [])])).ids).toEqual(["w"]);
    expect((await graph('has:"attachment" from:"alice"')).search).toBe('"hasAttachments:true AND from:\\"alice\\""');
    // Not a condition, so these are words.
    expect((await graph("Re: alice")).search).toBe('"Re AND alice"');
  });

  it.each(["from:", "label:", 'label:"" invoice', 'from:"" x', "in:", "invoice subject:"])("refuses a condition with nothing in it: %s", async (query) => {
    for (const run of [graph, zohoSearch]) await expect(run(query)).rejects.toThrow(/needs a value/);
  });
});

describe("conditions of the provider's own", () => {
  it("reach Outlook, in brackets too, and are refused by name on Zoho Mail", async () => {
    expect((await graph("body:(invoice OR receipt) participants:me")).search).toBe(`"(body:invoice OR body:receipt) AND participants:${ME}"`);
    expect((await graph("attachment:report body:me")).search).toBe('"attachment:report AND body:me"');
    expect((await graph("importance:(high OR low) kind: email")).search).toBe('"(importance:high OR importance:low) AND kind:email"');
    expect((await graph("received:2026-12-01..2026-12-27 sent>=2026-12-01")).search).toBe('"received:2026-12-01..2026-12-27 AND sent>=2026-12-01"');
    for (const query of ["body:invoice", "importance:high"]) await expect(zohoSearch(query)).rejects.toThrow(`${query} is not available for Zoho`);
  });

  it("read -is:unread as is:read", async () => {
    for (const run of [graph, zohoSearch]) {
      expect((await run("-is:unread in:inbox"))).toEqual(await run("is:read in:inbox"));
      await expect(run("is:unread -is:unread")).rejects.toThrow(/Search for each on its own/);
      await expect(run("-is:starred")).rejects.toThrow(/not available/);
    }
  });

  it("say how to write a date that cannot be read", async () => {
    for (const run of [graph, zohoSearch]) await expect(run("after:yesterday")).rejects.toThrow(/after:yesterday\. Write dates as 2026\/07\/01 and ages as 7d/);
  });
});

describe("dates on Zoho Mail", () => {
  const at = (id: string, date: string) => zohoMessage({ id, thread: id, from: "a@x.test", to: ME, subject: "invoice", body: "", date });
  const box = [at("4", "2026-08-01T00:00:00Z"), at("3", "2026-07-31T23:59:59Z"), at("2", "2026-07-01T00:00:00Z"), at("1", "2026-06-30T23:59:59Z")];

  it("are asked for as the first and last day anywhere, as Zoho reads them in the mailbox's own time zone, and kept exact on the results", async () => {
    const r = await zohoSearch("invoice after:2026/07/01 before:2026/08/01", box);
    expect(r.key).toBe("entire:invoice::fromDate:30-Jun-2026::toDate:01-Aug-2026");
    expect(r.ids).toEqual(["3", "2"]);
    expect(r.note).toBeUndefined();
  });

  it("say so when a full page held mail that is left out", async () => {
    const page = Array.from({ length: 200 }, (_, n) => at(String(n + 10), "2026-08-01T12:00:00Z"));
    const r = await zohoSearch("invoice before:2026/08/01", page);
    expect(r).toMatchObject({ ids: [], note: expect.stringMatching(/Older messages were not checked.*earlier before:/) });
    expect(r.view.limit).toBe(200);
    const label = await zohoSearch("label:work", page.map((m) => ({ ...m, folderId: "3" })));
    expect(label.note).toBe("Older messages were not checked for this.");
  });
});

describe("conditions with no equal", () => {
  it("are refused on Zoho Mail instead of searched as words", async () => {
    await expect(zohoSearch("bcc:bob@x.test")).rejects.toThrow(/bcc:bob@x\.test is not available for Zoho/);
    await expect(zohoSearch("size:1000")).rejects.toThrow(/not available/);
    expect((await zohoSearch("https://x.test/a")).key).toBe("entire:https://x.test/a");
  });

  it("use the account's address for me", async () => {
    expect((await graph("from:me")).search).toBe(`"from:${ME}"`);
    expect((await zohoSearch("to:me")).key).toBe(`to:${ME}`);
    expect((await graph("subject:me")).search).toBe('"subject:me"');
    expect((await graph("from:(me OR alice)")).search).toBe(`"from:${ME} OR from:alice"`);
    expect((await graph('from:"me" to:(bob ME)')).search).toBe(`"from:${ME} AND (to:bob AND to:${ME})"`);
    expect((await zohoSearch('from:"me"')).key).toBe(`sender:${ME}`);
  });
});

describe("search text", () => {
  it("is refused when it is very long, before it is read", async () => {
    const { input } = TOOL_BY_NAME.get("search")!;
    expect(input.safeParse({ account: "a", query: "x".repeat(2000) }).success).toBe(true);
    const long = input.safeParse({ account: "a", query: ") ".repeat(500_000) });
    expect(long.error?.issues[0].message).toMatch(/longer than 2,000 characters/);
    for (const query of [") ".repeat(1000), "(".repeat(2000), "-(a ".repeat(500), '"'.repeat(2000), "a".repeat(1999) + ":", "from:(".repeat(333)]) {
      const start = performance.now();
      await graph(query).catch((e) => expect(e.message).toMatch(/no word|needs a value/));
      expect(performance.now() - start).toBeLessThan(500);
    }
  });

  it("asks the fake Outlook what the real one was seen to answer", () => {
    const hits = (text: string) => [["tax", "2026-06-15"], ["bill", "2026-07-15"], ["tax bill", "2026-08-15"]].filter(([subject, date]) => outlookSearch(text)!(msMessage({ id: "m", conv: "c", from: "a@x.test", to: ME, subject, body: "", date: `${date}T00:00:00Z` }))).map(([subject]) => subject);
    expect(hits("subject:tax subject:bill")).toEqual(["tax", "bill", "tax bill"]);
    expect(hits("subject:tax AND subject:bill")).toEqual(["tax bill"]);
    expect(hits("received>=2026-07-01 AND received<2026-08-01")).toEqual(["bill"]);
    expect([outlookSearch("AND"), outlookSearch("from:alice AND"), outlookSearch("(a")]).toEqual([null, null, null]);
  });
});

describe("where a search looks", () => {
  it("includes archived and sent mail for a Zoho label", async () => {
    expect((await zohoSearch("label:work")).view).toMatchObject({ labelid: "11", includearchive: true, includesent: true });
    expect((await zohoSearch("in:inbox label:work")).view).toMatchObject({ folderId: "1", includearchive: undefined, includesent: undefined });
  });

  it("says when only the Zoho Inbox was read", async () => {
    expect((await zohoSearch("")).note).toMatch(/Only the Inbox was searched/);
    expect((await zohoSearch("in:inbox")).note).toBeUndefined();
  });

  it("says when Outlook junk could not be told apart", async () => {
    const junk = [mail("j", [], "jk")];
    expect((await graph("", junk, { ...MS, junkemail: "" })).note).toMatch(/Junk.*may be listed/);
    expect((await graph("invoice", junk, { ...MS, deleteditems: "" })).note).toMatch(/Deleted Items.*may be listed/);
    expect((await graph("in:inbox", [], { ...MS, junkemail: "" })).note).toBeUndefined();
    expect((await graph("", junk)).note).toBeUndefined();
  });
});
