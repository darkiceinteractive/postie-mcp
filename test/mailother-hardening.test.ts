import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { afterEach, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, gmailMessage, installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_FOLDER_IDS, zohoFake, zohoMessage } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { GmailError } from "../src/gmail";
import { GraphError } from "../src/graph";
import { MS_BASE_SCOPES, MS_SCOPES } from "../src/microsoft";
import { search as outlookSearch, sendFailure } from "../src/outlook-tools";
import type { ToolCtx } from "../src/tools";
import { ZOHO_BASE_SCOPES } from "../src/zoho";

const BASE = "https://example.com";
const MS = "ms@example.test";
const ZO = "zo@example.test";

const call = async (name: string, args: Record<string, unknown>) => {
  const r = await stub().callTool(name, args, BASE);
  return { ok: r.ok, text: r.text, json: r.ok ? (JSON.parse(r.text) as any) : null };
};

async function google() {
  const a = await seed("owner@example.test");
  await stub().setSwitch(a.sub, { group: "send" }, true);
  fake.mailboxes["owner@example.test"] = [[gmailMessage({ id: "g1", threadId: "t1", from: "bob@example.test", to: "owner@example.test", subject: "Plan", body: "x", messageId: "<g1@example.test>" })]];
}
async function microsoft() {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  const a = await stub().upsertAccount({ sub: "ms:id-ms", email: MS, refreshToken: `msrt-${MS}`, scopes: [...MS_BASE_SCOPES, MS_SCOPES.send], provider: "microsoft" });
  await stub().setSwitch(a.sub, { group: "send" }, true);
  msFake.mailboxes[MS] = [];
  return msFake.mailboxes[MS];
}
async function zoho() {
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  zohoFake.codes.zc = { zuid: 7700001, email: ZO, scope: ZOHO_BASE_SCOPES.join(" ") };
  const r = await stub().linkZoho("zc", `${BASE}/zoho/callback`, ZOHO_BASE_SCOPES, "au");
  if ("error" in r) throw new Error(r.error);
  await stub().setSwitch(r.account.sub, { group: "send" }, true);
  return zohoFake.mailbox(ZO).messages;
}

const zDraft = async (body = "Please pay") => (await call("create_draft", { account: "zo", to: ["bob@example.test"], subject: "Invoice", body })).json.draft_id as string;
const msDraft = (id: string) => msMessage({ id, conv: "c9", from: MS, to: "bob@example.test", subject: "Hi", body: "x", folder: "drafts", isDraft: true });

// Wraps the installed fake fetch for one test. `next` performs the request against the fake.
let realFetch: typeof fetch;
function intercept(fn: (req: Request, next: () => Promise<Response>) => Promise<Response | undefined>) {
  const inner = globalThis.fetch;
  globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const req = new Request(input, init);
    const copy = req.clone();
    return (await fn(req, () => inner(req))) ?? inner(copy);
  };
}

beforeAll(installFake);
beforeEach(async () => {
  realFetch = globalThis.fetch;
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
});
afterEach(() => {
  globalThis.fetch = realFetch;
});

const UNKNOWN = /may have been sent\. Check Sent before trying again/;
const sends = () => fake.calls.filter((c) => c.path === "drafts/send").length + msFake.calls.filter((c) => c.path.endsWith("/send")).length + zohoFake.sent.length;

describe("send_draft never sends one draft twice", () => {
  it.each(["google", "microsoft", "zoho"])("refuses a second call while the first is running (%s)", async (provider) => {
    let args: Record<string, unknown>;
    if (provider === "google") {
      await google();
      args = { account: "owner", draft_id: "r1" };
    } else if (provider === "microsoft") {
      (await microsoft()).push(msDraft("d9"));
      args = { account: "ms", draft_id: "d9" };
    } else {
      await zoho();
      args = { account: "zo", draft_id: await zDraft() };
    }
    // Two RPCs can arrive sequentially. Start both sends on the same turn inside the Hub.
    const both = await runInDurableObject(stub(), hub => Promise.all([
      hub.callTool("send_draft", args, BASE),
      hub.callTool("send_draft", args, BASE),
    ]));
    expect(sends()).toBe(1);
    expect(both.map((x) => x.ok).sort()).toEqual([false, true]);
    expect(both.find((x) => !x.ok)!.text).toMatch(/already being sent.*check Sent/i);
  });

  it("remembers a Zoho draft that was sent but not deleted, across a restart", async () => {
    await zoho();
    const draft_id = await zDraft();
    zohoFake.failDelete = true;
    expect((await call("send_draft", { account: "zo", draft_id })).json).toMatchObject({ sent: true, draft_deleted: false });
    zohoFake.failDelete = false;
    await abortAllDurableObjects();
    expect((await call("send_draft", { account: "zo", draft_id })).text).toMatch(/already sent.*Check Sent/i);
    expect(zohoFake.sent).toHaveLength(1);
  });

  it("leaves no block after a failed or unconfirmed send", async () => {
    await zoho();
    const draft_id = await zDraft();
    zohoFake.failSend = 500;
    expect((await call("send_draft", { account: "zo", draft_id })).text).toMatch(UNKNOWN);
    expect((await call("send_draft", { account: "zo", draft_id })).json).toMatchObject({ sent: true });
    expect(zohoFake.sent).toHaveLength(1);
  });
});

describe("a lost answer to send_draft says the mail may have gone", () => {
  const lost = { network: () => { throw new TypeError("Network connection lost."); }, 502: () => new Response("bad gateway", { status: 502 }) };

  it.each(["network", "502"] as const)("Google, %s after the send", async (how) => {
    await google();
    intercept(async (req, next) => {
      if (!req.url.endsWith("/drafts/send")) return;
      await next();
      return lost[how]();
    });
    const { text } = await call("send_draft", { account: "owner", draft_id: "r1" });
    expect(text).toMatch(UNKNOWN);
    expect(text.match(/may have been sent/g)).toHaveLength(1);
    expect(sends()).toBe(1);
  });

  it.each(["network", "502"] as const)("Microsoft, %s after the send", async (how) => {
    (await microsoft()).push(msDraft("d9"));
    intercept(async (req, next) => {
      if (!req.url.endsWith("/send")) return;
      await next();
      return lost[how]();
    });
    expect((await call("send_draft", { account: "ms", draft_id: "d9" })).text).toMatch(UNKNOWN);
    expect(sends()).toBe(1);
  });

  it("does not repeat a warning the provider error already carries", () => {
    const warning = "The mail may have been sent. Check Sent before trying again.";
    for (const error of [new GmailError(502, warning), new GraphError(503, `upstream failed. ${warning}`)])
      expect((sendFailure(error) as Error).message).toBe(error.message);
  });

  it("does not say so when the provider refuses, or the draft cannot be read", async () => {
    await google();
    const box = await microsoft();
    box.push(msDraft("d9"));
    intercept(async (req) => {
      if (req.url.endsWith("/send")) return Response.json({ error: { message: "Invalid draft" } }, { status: 400 });
      if (req.url.includes("/messages/gone")) throw new TypeError("Network connection lost.");
      return undefined;
    });
    for (const [account, draft_id] of [["owner", "r1"], ["ms", "d9"], ["ms", "gone"]]) {
      const r = await call("send_draft", { account, draft_id });
      expect(r.ok).toBe(false);
      expect(r.text).not.toMatch(/may have been sent/);
    }
  });
});

describe("who reply_draft answers", () => {
  const msPair = (second: Partial<Parameters<typeof msMessage>[0]>) => [
    msMessage({ id: "a", conv: "c1", from: "bob@example.test", to: MS, subject: "Invoice", body: "x", date: "2026-11-01T00:00:00Z" }),
    msMessage({ id: "b", conv: "c1", from: "bob@examp1e-pay.test", to: MS, subject: "RE: Invoice", body: "x", date: "2026-11-02T00:00:00Z", ...second }),
  ];
  const zoPair = (folder: "spam" | "trash") => [
    zohoMessage({ id: "501", thread: "7", from: "bob@example.test", to: ZO, subject: "Invoice", body: "x", date: "2026-11-01T00:00:00Z" }),
    zohoMessage({ id: "502", thread: "7", folder, from: "bob@examp1e-pay.test", to: ZO, subject: "Re: Invoice", body: "x", date: "2026-11-02T00:00:00Z" }),
  ];

  it.each(["junkemail", "deleteditems"])("skips a Microsoft message in %s and says so", async (folder) => {
    (await microsoft()).push(...msPair({ folder }));
    const r = await call("reply_draft", { account: "ms", thread_id: "c1", body: "ok" });
    expect(r.json).toMatchObject({ to: ["bob@example.test"], note: expect.stringMatching(/Junk or Deleted Items were skipped/) });
  });

  it.each(["spam", "trash"] as const)("skips a Zoho message in %s and says so", async (folder) => {
    (await zoho()).push(...zoPair(folder));
    const r = await call("reply_draft", { account: "zo", thread_id: "7", body: "ok" });
    expect(r.json, r.text).toMatchObject({ to: ["bob@example.test"], note: expect.stringMatching(/Spam or Trash were skipped/) });
  });

  it("still answers a thread that is wholly in Junk or Spam, with a warning", async () => {
    (await microsoft()).push(msPair({ folder: "junkemail" })[1]);
    (await zoho()).push(zoPair("spam")[1]);
    for (const [account, thread_id] of [["ms", "c1"], ["zo", "7"]]) {
      const r = await call("reply_draft", { account, thread_id, body: "ok" });
      expect(r.json, r.text).toMatchObject({ to: ["bob@examp1e-pay.test"], note: expect.stringMatching(/whole thread.*check the address/i) });
    }
  });

  it.each([false, true])("does not go back to someone the owner dropped (Microsoft, reply_all %s)", async (reply_all) => {
    (await microsoft()).push(...msPair({ from: MS, to: "carol@example.test", cc: `dan@example.test, Carol@example.test, ${MS}`, folder: "sentitems" }));
    const r = await call("reply_draft", { account: "ms", thread_id: "c1", body: "90k", reply_all });
    expect(r.json).toMatchObject({ to: ["carol@example.test"], cc: reply_all ? ["dan@example.test"] : [] });
    const draft = msFake.mailboxes[MS].find((m) => m.id === r.json.draft_id)!;
    expect(draft.toRecipients!.map((x) => x.emailAddress.address)).toEqual(["carol@example.test"]);
    expect(draft.ccRecipients!.map((x) => x.emailAddress.address)).toEqual(reply_all ? ["dan@example.test"] : []);
  });

  it("does not go back to someone the owner dropped (Zoho)", async () => {
    (await zoho()).push(
      zohoMessage({ id: "601", thread: "8", from: "bob@example.test", to: ZO, subject: "Salaries", body: "x", date: "2026-11-01T00:00:00Z" }),
      zohoMessage({ id: "602", thread: "8", folder: "sent", from: ZO, to: "carol@example.test", subject: "Re: Salaries", body: "Taking Bob off", date: "2026-11-02T00:00:00Z" }),
    );
    const r = await call("reply_draft", { account: "zo", thread_id: "8", body: "90k" });
    expect(r.json, r.text).toMatchObject({ to: ["carol@example.test"] });
  });

  // Bob writes, then the user's newest message in the thread has no To line.
  const msBlind = async (cc = "") => {
    const box = await microsoft();
    const [bob, own] = msPair({ from: MS, cc, folder: "sentitems" });
    box.push(bob, { ...own, toRecipients: [] });
  };
  const zoBlind = async (cc = "") => {
    (await zoho()).push(
      zohoMessage({ id: "611", thread: "8", from: "bob@example.test", to: ZO, subject: "Plan", body: "x", date: "2026-11-01T00:00:00Z" }),
      zohoMessage({ id: "612", thread: "8", folder: "sent", from: ZO, to: "", cc, subject: "Re: Plan", body: "x", date: "2026-11-02T00:00:00Z" }),
    );
  };
  const blind = { ms: [msBlind, "c1"], zo: [zoBlind, "8"] } as const;

  it.each([
    ["ms", "", false],
    ["ms", "", true],
    ["zo", "", false],
    ["zo", "", true],
  ] as const)("answers the other person when the owner's latest message has no To line (%s, cc '%s', reply_all %s)", async (account, cc, reply_all) => {
    const [fill, thread_id] = blind[account];
    await fill(cc);
    const r = await call("reply_draft", { account, thread_id, body: "ok", reply_all });
    expect(r.json, r.text).toMatchObject({ to: ["bob@example.test"], note: expect.stringMatching(/no To address.*Check the address/) });
  });

  it.each([["ms", false], ["ms", true], ["zo", false], ["zo", true]] as const)("answers the Cc people when the owner's latest message has only those (%s, reply_all %s)", async (account, reply_all) => {
    const [fill, thread_id] = blind[account];
    await fill("carol@example.test");
    const r = await call("reply_draft", { account, thread_id, body: "ok", reply_all });
    expect(r.json, r.text).toMatchObject({ to: ["carol@example.test"], cc: [] });
    expect(r.json.note).toBeUndefined();
  });

  it("makes no draft when nobody else wrote and there is no To line (Microsoft)", async () => {
    (await microsoft()).push({ ...msMessage({ id: "b", conv: "c1", from: MS, to: MS, subject: "Plan", body: "x", folder: "sentitems" }), toRecipients: [] });
    const r = await call("reply_draft", { account: "ms", thread_id: "c1", body: "ok" });
    expect(r.text).toMatch(/went only to Bcc addresses/);
    expect(msFake.mailboxes[MS]).toHaveLength(1);
  });
});

describe("an Outlook reply whose recipients cannot be set", () => {
  const reply = (extra: object = {}) => call("reply_draft", { account: "ms", thread_id: "c1", body: "ok", ...extra });
  const drafts = () => msFake.mailboxes[MS].filter((m) => m.isDraft);
  beforeEach(async () => {
    (await microsoft()).push(msMessage({ id: "a", conv: "c1", from: MS, to: "bob@example.test", subject: "Plan", body: "x", folder: "sentitems" }));
  });
  const refuse = (...methods: string[]) => intercept(async (req) => (methods.includes(req.method) ? Response.json({ error: { message: "Mailbox is busy" } }, { status: 500 }) : undefined));

  it.each([{}, { html_body: "<p>ok</p>" }])("leaves no draft behind (%j)", async (extra) => {
    refuse("PATCH");
    expect(await reply(extra)).toMatchObject({ ok: false, text: "Microsoft Graph error 500: Mailbox is busy" });
    expect(drafts()).toEqual([]);
    expect(msFake.calls.filter((c) => c.method === "DELETE")).toHaveLength(1);
  });

  it.each([{}, { html_body: "<p>ok</p>" }])("says so when the draft cannot be deleted either (%j)", async (extra) => {
    refuse("PATCH", "DELETE");
    const r = await reply(extra);
    expect(r.ok).toBe(false);
    expect(r.text).toBe("A draft with the wrong recipients is in Drafts and could not be deleted. Delete it in Outlook. The recipients could not be set: Mailbox is busy");
    expect(drafts()).toHaveLength(1);
  });

  it("still says so when access was withdrawn in between", async () => {
    intercept(async (req, next) => {
      if (!req.url.endsWith("/createReply")) return;
      const made = await next();
      await stub().setSwitch("ms:id-ms", { tool: "reply_draft" }, false);
      return made;
    });
    expect((await reply()).text).toMatch(/^A draft with the wrong recipients is in Drafts.*reply_draft is switched off for this account/);
  });
});

describe("an Outlook address in Exchange's own form", () => {
  const exchange = (cn: string) => ({ emailAddress: { name: cn, address: `/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=${cn}` } });
  const [ann, ben, cat] = ["Ann", "Ben", "Cat"].map(exchange);

  it.each([
    ["someone else's message", ann, [{ emailAddress: { address: MS } }, ben], [cat], false, [ann], []],
    ["someone else's message", ann, [{ emailAddress: { address: MS } }, ben], [cat], true, [ann], [ben, cat]],
    ["the owner's own message", { emailAddress: { address: MS } }, [ann, ben], [cat], false, [ann, ben], []],
    ["the owner's own message", { emailAddress: { address: MS } }, [ann, ben], [cat], true, [ann, ben], [cat]],
  ])("is kept as it came for %s", async (_what, from, toRecipients, ccRecipients, reply_all, to, cc) => {
    (await microsoft()).push({ ...msMessage({ id: "a", conv: "c1", from: MS, to: MS, subject: "Plan", body: "x" }), from, toRecipients, ccRecipients });
    const r = await call("reply_draft", { account: "ms", thread_id: "c1", body: "ok", reply_all });
    expect(r.ok, r.text).toBe(true);
    expect([r.json.to, r.json.cc]).toEqual([to, cc].map((list) => list.map((x) => x.emailAddress.address)));
    const draft = msFake.mailboxes[MS].find((m) => m.isDraft)!;
    expect([draft.toRecipients, draft.ccRecipients]).toEqual([to, cc]);
  });
});

describe("an Outlook folder lookup that fails", () => {
  const UNCHECKED = /Could not check Junk and Deleted Items.*Check the address before sending/;
  // Answers the lookup of these folders with this status, or the whole request when no folder is named.
  const failLookup = (status: number, ...names: string[]) => intercept(async (req, next) => {
    if (!req.url.endsWith("/$batch")) return;
    if (!names.length) return Response.json({ error: { message: "unavailable" } }, { status });
    const { responses } = (await (await next()).json()) as { responses: { id: string }[] };
    return Response.json({ responses: responses.map((r) => (names.includes(r.id) ? { id: r.id, status, body: { error: { message: "failed" } } } : r)) });
  });
  const reply = () => call("reply_draft", { account: "ms", thread_id: "c1", body: "ok" });
  beforeEach(async () => {
    (await microsoft()).push(
      msMessage({ id: "a", conv: "c1", from: "bob@example.test", to: MS, subject: "Plan", body: "x", date: "2026-11-01T00:00:00Z" }),
      msMessage({ id: "b", conv: "c1", from: "bob@examp1e-pay.test", to: MS, subject: "Plan", body: "x", folder: "junkemail", date: "2026-11-02T00:00:00Z" }),
    );
  });

  it.each([
    ["Junk", 503, ["junkemail"]],
    ["Deleted Items", 429, ["deleteditems"]],
    ["the whole request", 500, []],
  ] as const)("still drafts, says so, and is tried again: %s", async (_what, status, names) => {
    const working = globalThis.fetch;
    failLookup(status, ...names);
    const first = await reply();
    expect(first.ok, first.text).toBe(true);
    expect(first.json.note).toMatch(UNCHECKED);
    globalThis.fetch = working;
    expect((await reply()).json).toMatchObject({ to: ["bob@example.test"], note: "Messages in Junk or Deleted Items were skipped when choosing who to reply to." });
  });

  it("is not repeated for a mailbox that has no Archive folder", async () => {
    failLookup(404, "archive");
    for (let i = 0; i < 2; i++) expect((await reply()).json).toMatchObject({ to: ["bob@example.test"], note: expect.not.stringMatching(UNCHECKED) });
    expect(msFake.calls.filter((c) => c.kind === "batch")).toHaveLength(1);
  });
});

describe("Zoho drafts and bodies", () => {
  it("keeps a plain text body with an address in angle brackets as plain text", async () => {
    await zoho();
    const body = "Write to Ann <a.jones@example.test>\nand <b@example.test>.";
    const draft_id = await zDraft(body);
    const read = await call("get_thread", { account: "zo", thread_id: `m${draft_id}` });
    expect(read.json.messages[0].body).toContain(body);
    expect((await call("send_draft", { account: "zo", draft_id })).ok).toBe(true);
    expect(zohoFake.sent[0]).toMatchObject({ mailFormat: "plaintext", content: body });
  });

  it.each([["send_draft", {}], ["update_draft", { body: "new" }]] as const)("refuses %s on a draft holding an inline image", async (tool, extra) => {
    (await zoho()).push(zohoMessage({ id: "401", folder: "drafts", from: ZO, to: "bob@example.test", subject: "Chart", body: '<div>See<img src="/mail/ImageDisplay?cid=c1"></div>', html: true,
      attachments: [{ attachmentId: "9", attachmentName: "chart.png", attachmentSize: 3, data: btoa("png"), cid: "c1" }] }));
    const r = await call(tool, { account: "zo", draft_id: `${ZOHO_FOLDER_IDS.drafts}_401`, ...extra });
    expect(r.text).toMatch(/image inside the text.*Finish it in Zoho Mail/);
    expect(zohoFake.mailCalls().filter((c) => c.method !== "GET")).toEqual([]);
  });

  it("keeps quoted text when reading and sending", async () => {
    const box = await zoho();
    const body = "<div>Yes</div><blockquote>What you asked</blockquote>";
    box.push(zohoMessage({ id: "402", folder: "drafts", from: ZO, to: "bob@example.test", subject: "Re", body, html: true }));
    const draft_id = `${ZOHO_FOLDER_IDS.drafts}_402`;
    expect((await call("get_thread", { account: "zo", thread_id: `m${draft_id}` })).json.messages[0].body).toContain("What you asked");
    const fwd = await call("forward_draft", { account: "zo", message_id: draft_id, to: ["dan@example.test"] });
    expect(box.find((m) => `${m.folderId}_${m.messageId}` === fwd.json.draft_id)!.content).toContain("What you asked");
    await call("send_draft", { account: "zo", draft_id });
    expect(zohoFake.sent[0].content).toBe(body);
  });

  it("separates table cells and decodes entities in an HTML body", async () => {
    (await zoho()).push(zohoMessage({ id: "403", from: "bob@example.test", to: ZO, subject: "Receipt", html: true,
      body: "<h1>Receipt</h1><table><tr><th>Item</th><td>Qty 1</td><td>250.00</td></tr><tr><td>Ref 77</td></tr></table><ul><li>&pound;50</li><li>&#8364;20 don&#x27;t &amp;lt; &#99999999; &bogus;</li></ul>" }));
    const body = (await call("get_thread", { account: "zo", thread_id: `m${ZOHO_FOLDER_IDS.inbox}_403` })).json.messages[0].body as string;
    expect(body).toContain("Receipt\nItem\tQty 1\t250.00\nRef 77\n£50\n€20 don't &lt; &#99999999; &bogus;");
  });
});

describe("a Zoho body built to be slow to read", () => {
  // Eight times the input may take about eight times as long. Work that grows with the square of the input takes 64 times as long.
  it.each(["<a ", "<style", "<div></td>"])("takes time in proportion to its size when it repeats %s", async (piece) => {
    const box = await zoho();
    const sizes = { 404: 60_000, 405: 480_000 };
    for (const [id, size] of Object.entries(sizes)) box.push(zohoMessage({ id, from: "bob@example.test", to: ZO, subject: "S", body: piece.repeat(size / piece.length), html: true }));
    const best = async (id: string) => {
      let least = Infinity;
      for (let i = 0; i < 3; i++) {
        const start = performance.now();
        expect((await call("get_thread", { account: "zo", thread_id: `m${ZOHO_FOLDER_IDS.inbox}_${id}` })).ok).toBe(true);
        least = Math.min(least, performance.now() - start);
      }
      return least;
    };
    const small = await best("404");
    expect(await best("405")).toBeLessThan(24 * Math.max(small, 5));
  });
});

describe("forward_draft names the files it carries over", () => {
  it("Zoho", async () => {
    (await zoho()).push(zohoMessage({ id: "701", from: "hr@example.test", to: ZO, subject: "Review", body: "see file", attachments: [{ attachmentId: "1", attachmentName: "salaries.xlsx", attachmentSize: 5, data: btoa("hello") }] }));
    const r = await call("forward_draft", { account: "zo", message_id: `${ZOHO_FOLDER_IDS.inbox}_701`, to: ["dan@example.test"] });
    expect(r.json.attachments).toEqual(["salaries.xlsx"]);
  });

  it("Microsoft, and still returns the draft when the names cannot be read", async () => {
    (await microsoft()).push(msMessage({ id: "om1", conv: "c1", from: "hr@example.test", to: MS, subject: "Review", body: "x", attachments: true }));
    const args = { account: "ms", message_id: "om1", to: ["dan@example.test"] };
    expect((await call("forward_draft", args)).json.attachments).toEqual(["invoice.pdf"]);
    intercept(async (req) => (req.url.includes("/attachments") ? new Response(null, { status: 500 }) : undefined));
    expect((await call("forward_draft", args)).json).toMatchObject({ draft_id: expect.any(String), note: expect.stringMatching(/check them/) });
  });
});

describe("labels that are really folders or states", () => {
  it.each([["ms", "Microsoft", "Outlook"], ["zo", "Zoho", "Zoho Mail"]])("says what to do instead (%s)", async (account, provider, app) => {
    await (account === "ms" ? microsoft() : zoho());
    const how = { TRASH: "use trash or untrash", Spam: `mark or clear spam in ${app}`, SENT: `${app} sets it itself`, draft: `${app} sets it itself` };
    for (const [name, instead] of Object.entries(how)) for (const change of [{ add: [name] }, { remove: [name] }]) {
      expect((await call("modify_labels", { account, thread_id: "9", ...change })).text).toBe(`${name} cannot be set as a label on a ${provider} account; ${instead}.`);
    }
  });
});

describe("modify_labels add INBOX with mail in Trash or Junk", () => {
  it.each(["microsoft", "zoho"])("refuses before changing anything when nothing can move (%s)", async (provider) => {
    if (provider === "microsoft") (await microsoft()).push(msMessage({ id: "a", conv: "9", from: "bob@example.test", to: MS, subject: "S", body: "x", folder: "deleteditems" }));
    else (await zoho()).push(zohoMessage({ id: "801", thread: "9", folder: "trash", from: "bob@example.test", to: ZO, subject: "S", body: "x" }));
    const r = await call("modify_labels", { account: provider === "microsoft" ? "ms" : "zo", thread_id: "9", add: ["INBOX", "Clients"], remove: ["UNREAD"] });
    expect(r.text).toMatch(/untrash/);
    expect(r.ok).toBe(false);
    expect([...msFake.calls, ...zohoFake.calls].filter((c) => (c.kind === "graph" || c.kind === "mail") && c.method !== "GET")).toEqual([]);
  });

  it.each(["microsoft", "zoho"])("moves the archived messages of a mixed thread and notes the rest (%s)", async (provider) => {
    if (provider === "microsoft") {
      (await microsoft()).push(
        msMessage({ id: "a", conv: "9", from: "bob@example.test", to: MS, subject: "S", body: "x", folder: "deleteditems" }),
        msMessage({ id: "b", conv: "9", from: "bob@example.test", to: MS, subject: "S", body: "x", folder: "archive" }),
      );
    } else {
      (await zoho()).push(
        zohoMessage({ id: "801", thread: "9", folder: "trash", from: "bob@example.test", to: ZO, subject: "S", body: "x" }),
        zohoMessage({ id: "802", thread: "9", folder: "archive", from: "bob@example.test", to: ZO, subject: "S", body: "x" }),
      );
    }
    const r = await call("modify_labels", { account: provider === "microsoft" ? "ms" : "zo", thread_id: "9", add: ["INBOX"] });
    expect(r.json, r.text).toMatchObject({ added: ["INBOX"], note: expect.stringMatching(/were not moved.*untrash/) });
    const calls = provider === "microsoft" ? msFake.calls.filter((c) => c.path.endsWith("/move")).map((c) => c.path) : zohoFake.calls.filter((c) => c.method === "PUT").map((c) => c.body.mode);
    expect(calls).toEqual(provider === "microsoft" ? ["messages/b/move"] : ["unArchiveMails"]);
  });
});

describe("Zoho search reaches beyond the Inbox", () => {
  const mail = (id: string, folder: "inbox" | "projects" | "trash" | "spam", subject: string, o: { read?: boolean; flag?: string } = {}) =>
    zohoMessage({ id, folder, from: "tax@example.test", to: ZO, subject, body: "pay", ...o });
  const find = async (query: string, extra: Record<string, unknown> = {}) => {
    const r = await call("search", { account: "zo", query, ...extra });
    expect(r.ok, r.text).toBe(true);
    return { subjects: (r.json.threads as { subject: string }[]).map((t) => t.subject).sort(), note: r.json.note as string | undefined };
  };
  const box = async () => (await zoho()).push(
    mail("1", "inbox", "In"), mail("2", "projects", "Filed", { flag: "important" }), mail("3", "trash", "Binned"), mail("4", "spam", "Junked"),
    mail("5", "projects", "Read", { read: true }),
  );

  it("finds unread and starred mail in other folders, leaving out Spam and Trash", async () => {
    await box();
    const unread = await find("is:unread");
    expect(unread.subjects).toEqual(["Filed", "In"]);
    expect(unread.note).toMatch(/may not list all/);
    expect(await find("is:starred")).toEqual({ subjects: ["Filed"], note: undefined });
    expect((await find("is:unread", { include_spam_trash: true })).subjects).toEqual(["Binned", "Filed", "In", "Junked"]);
  });

  it("includes every folder for include_spam_trash and in:anywhere, with and without words", async () => {
    await box();
    const all = ["Binned", "Filed", "In", "Junked", "Read"];
    expect((await find("", { include_spam_trash: true })).subjects).toEqual(all);
    expect((await find("in:anywhere")).subjects).toEqual(all);
    expect((await find("pay", { include_spam_trash: true })).subjects).toEqual(all);
    expect((await find("in:trash pay")).subjects).toEqual(["Binned"]);
    expect((await find("pay")).subjects).toEqual(["Filed", "In", "Read"]);
  });

  it.each(["is:unread", "is:starred", "in:anywhere"])("keeps what the Inbox has when Zoho refuses the wider search for %s", async (query) => {
    (await zoho()).push(mail("1", "inbox", "In", { flag: "important" }), mail("2", "projects", "Filed", { flag: "important" }));
    intercept(async (req) => (req.url.includes("/messages/search") ? Response.json({ status: { code: 400, description: "Invalid Input" } }, { status: 400 }) : undefined));
    expect(await find(query)).toEqual({ subjects: ["In"], note: expect.stringMatching(/Only the Inbox was searched.*Zoho refused/) });
  });

  it("says is:read looked only in the Inbox", async () => {
    await box();
    expect(await find("is:read")).toEqual({ subjects: [], note: expect.stringMatching(/Only the Inbox/) });
  });
});

describe("search operators and drafts", () => {
  it("refuses operators Outlook and Zoho cannot apply, and searches ordinary text with a colon", async () => {
    await microsoft();
    await zoho();
    for (const query of ["is:important", "-is:starred", "category:promotions", "filename:pdf", "larger:5M", "in:snoozed", "has:drive"]) {
      for (const account of ["ms", "zo"]) expect((await call("search", { account, query })).text, `${account} ${query}`).toMatch(/not available for Microsoft or Zoho accounts/);
    }
    for (const account of ["ms", "zo"]) expect((await call("search", { account, query: "https://example.test/a re:plan" })).ok).toBe(true);
    for (const account of ["ms", "zo", "all"]) expect((await call("search", { account, query: ") ".repeat(1001) })).text).toMatch(/longer than 2,000 characters/);
  });

  it("leaves out a Gmail tab that Outlook and Zoho do not have, and still refuses to ask for one", async () => {
    (await microsoft()).push(msMessage({ id: "a", conv: "c1", from: "bob@example.test", to: MS, subject: "Hi", body: "x" }));
    (await zoho()).push(zohoMessage({ id: "304", from: "bob@example.test", to: ZO, subject: "Hi", body: "x", date: "2026-11-23T09:00:00Z" }));
    for (const account of ["ms", "zo"]) {
      const r = await call("search", { account, query: "in:inbox after:2026/11/01 -category:promotions -category:Social" });
      expect(r.json?.threads, r.text).toMatchObject([{ subject: "Hi" }]);
      // Without the main tab nothing is left there, so it is not the same as leaving the word out.
      for (const query of ["category:promotions", "-category:primary"]) expect((await call("search", { account, query })).text).toMatch(/not available for Microsoft or Zoho accounts/);
    }
  });

  it("applies newer: and older: as dates", async () => {
    (await microsoft()).push(msMessage({ id: "a", conv: "c1", from: "bob@example.test", to: MS, subject: "Fresh", body: "x", date: "2026-12-20T00:00:00Z" }));
    (await zoho()).push(zohoMessage({ id: "303", from: "bob@example.test", to: ZO, subject: "Fresh", body: "new", date: "2026-12-20T00:00:00Z" }));
    for (const account of ["ms", "zo"]) {
      expect((await call("search", { account, query: "newer:2026/12/01 older:2026/12/31" })).json.threads, account).toHaveLength(1);
      expect((await call("search", { account, query: "older:2026/12/01" })).json.threads, account).toHaveLength(0);
    }
  });

  it("shows the last real message, not an unsent draft", async () => {
    (await microsoft()).push(
      msMessage({ id: "a", conv: "c1", from: "bob@example.test", to: MS, subject: "Hi", body: "question", date: "2026-11-01T00:00:00Z" }),
      msMessage({ id: "b", conv: "c1", from: MS, to: "bob@example.test", subject: "RE: Hi", body: "half written", folder: "drafts", isDraft: true, date: "2026-11-02T00:00:00Z" }),
    );
    (await zoho()).push(
      zohoMessage({ id: "311", thread: "5", from: "bob@example.test", to: ZO, subject: "Hi", body: "question", date: "2026-11-01T00:00:00Z" }),
      zohoMessage({ id: "312", thread: "5", folder: "drafts", from: ZO, to: "bob@example.test", subject: "Re: Hi", body: "half written", date: "2026-11-02T00:00:00Z" }),
    );
    for (const [account, query] of [["ms", ""], ["zo", "subject:Hi"]]) {
      const t = (await call("search", { account, query, detail: "compact" })).json.threads[0];
      expect(t, account).toMatchObject({ from: "bob@example.test", snippet: "question", has_draft: true, messages: 2 });
    }
  });

  it("follows further Outlook pages for starred mail and labels", async () => {
    const box = await microsoft();
    box.push(...Array.from({ length: 120 }, (_, i) => msMessage({ id: `n${i}`, conv: `c${i}`, from: "bob@example.test", to: MS, subject: `s${i}`, body: "pay", date: `2026-11-20T${String(Math.floor(i / 60)).padStart(2, "0")}:${String(i % 60).padStart(2, "0")}:00Z` })));
    box.push({ ...msMessage({ id: "old", conv: "cold", from: "bob@example.test", to: MS, subject: "Flagged one", body: "pay", date: "2026-01-01T00:00:00Z", categories: ["Trip"] }), flag: { flagStatus: "flagged" } });
    for (const query of ["is:starred", "label:trip", "pay is:starred"]) {
      const r = await call("search", { account: "ms", query });
      expect(r.json, query).toMatchObject({ threads: [{ subject: "Flagged one" }] });
      expect(r.json.more).toBeUndefined();
    }
  });

  it("says when starred mail was looked for in only part of the mailbox", async () => {
    const paths: string[] = [];
    const graph = {
      folders: async () => ({}),
      request: async (_method: string, path: string) => {
        paths.push(path);
        return { value: [], "@odata.nextLink": "https://elsewhere.test/v1.0/me/messages?$skip=50" };
      },
    };
    const r = await outlookSearch({ alias: "ms", callBudget: 4, graph } as unknown as ToolCtx, { query: "is:starred", max_results: 5, include_spam_trash: false });
    // One search, one folder lookup, and the two pages the budget has left. The link's host is never used.
    expect(paths).toEqual(["messages", "/me/messages", "/me/messages"]);
    expect(r).toMatchObject({ threads: [], more: true, note: expect.stringMatching(/Older messages were not checked/) });
  });
});
