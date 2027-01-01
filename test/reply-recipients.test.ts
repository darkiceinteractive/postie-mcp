// One table of threads and who a reply to each goes to, run against every provider. The addresses are read from the draft that was stored.
import { abortAllDurableObjects, reset } from "cloudflare:test";
import { afterEach, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, gmailMessage, installFake, rawOf } from "./fake-google";
import { FOLDER_IDS, MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_FOLDER_IDS, zohoFake, zohoMessage } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { MS_BASE_SCOPES, MS_SCOPES } from "../src/microsoft";
import { isAddrSpec } from "../src/mime";
import { bareAddress, mailboxes, splitAddresses } from "../src/tool-common";
import { ZOHO_BASE_SCOPES } from "../src/zoho";

const ME = "owner@example.test";
const BOB = "bob@example.test";
const CAROL = "carol@example.test";
const DAN = "dan@example.test";
const LIST = "list@example.test";
const ALIAS = "sales@brand.test";
const NOBODY = "undisclosed-recipients:;";

type Mail = { from: string; to?: string; cc?: string; bcc?: string; replyTo?: string; in?: "sent" | "junk" | "bin" | "drafts" };
type Goes = { to: string[]; cc?: string[] };
// `note` is expected on both replies, `plainNote` and `allNote` on that reply only.
type Case = { what: string; thread: Mail[]; answers?: number; plain?: Goes; all?: Goes; note?: RegExp; plainNote?: RegExp; allNote?: RegExp; refused?: RegExp };

const SKIPPED = /^Your own last message was skipped/;
const FORM = /^This message came from your own address, as website forms send it/;
const SKIPPED_FORM = /^Your own last message was skipped.*website forms send it/;
const own = (m: Omit<Mail, "from">): Mail => ({ from: `Owner <${ME}>`, in: "sent", ...m });
const bob = (m: Partial<Mail> = {}): Mail => ({ from: `Bob <${BOB}>`, to: ME, ...m });

// `answers` is the index of the message replied to, the newest by default. `all` is the reply_all result, the same as `plain` by default.
const CASES: Case[] = [
  // Someone else wrote last.
  { what: "a mail to the owner", thread: [bob()], plain: { to: [BOB] } },
  { what: "a mail to several people", thread: [bob({ to: `Owner <${ME}>, ${DAN}`, cc: `${CAROL}, ${ME}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN, CAROL] } },
  { what: "a mail with the owner in Cc", thread: [bob({ to: DAN, cc: "Owner@Example.test" })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN] } },
  { what: "a mail that repeats addresses in another case", thread: [bob({ to: `${ME}, BOB@example.test, ${DAN}`, cc: "Dan@Example.test" })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN] } },
  { what: "a mail with a Reply-To", thread: [bob({ replyTo: `List <${LIST}>`, cc: `${LIST}, ${CAROL}` })], plain: { to: [LIST] }, all: { to: [LIST], cc: [CAROL] } },
  { what: "a mail with two Reply-To addresses", thread: [bob({ replyTo: `${LIST}, ${DAN}`, cc: DAN })], plain: { to: [LIST, DAN] } },
  { what: "a Reply-To that has the owner in it", thread: [bob({ replyTo: `${ME}, ${LIST}` })], plain: { to: [LIST] } },
  { what: "a Reply-To that is only the owner", thread: [bob({ replyTo: ME })], plain: { to: [BOB] } },
  { what: "a mail with undisclosed recipients", thread: [bob({ to: NOBODY })], plain: { to: [BOB] } },
  { what: "a mail to the owner's plus address", thread: [bob({ to: `${DAN}, owner+plans@example.test` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN] } },
  { what: "a mail with no sender", thread: [{ from: "", to: ME }], refused: /no address to reply to/ },
  { what: "a mail with a name and no address in Cc", thread: [bob({ cc: `Sales Team, ${CAROL}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL] }, allNote: /Left out.*"[^"]*Sales Team/ },
  { what: "a mail whose Reply-To is a name without an address", thread: [bob({ replyTo: "Help Desk" })], plain: { to: [BOB] }, note: /Left out.*"[^"]*Help Desk/ },

  // A display name is written by the sender, so an address inside it is not the address.
  { what: "a sender whose name holds another address", thread: [bob({ from: `"Bob <bob@old.test>" <${BOB}>` })], plain: { to: [BOB] } },
  { what: "a sender whose name holds the owner's address", thread: [bob({ from: `"Owner <${ME}>" <${BOB}>` })], plain: { to: [BOB] } },
  { what: "a sender whose name holds escaped quotes and another address", thread: [bob({ from: `"Bob \\"Bo\\" <bob@old.test>" <${BOB}>` })], plain: { to: [BOB] } },
  { what: "a Reply-To whose name holds another address", thread: [bob({ replyTo: `"List <bob@old.test>" <${LIST}>` })], plain: { to: [LIST] } },
  { what: "Cc people whose names hold brackets", thread: [bob({ cc: `"Carol <Accounts>" <${CAROL}>, "Dan <${ME}>" <${DAN}>` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL, DAN] } },
  { what: "an own mail to someone whose name holds another address", thread: [own({ to: `"Bob <bob@old.test>" <${BOB}>` })], plain: { to: [BOB] } },

  // The owner wrote last, to someone.
  { what: "an own mail to someone", thread: [bob({ cc: DAN }), own({ to: CAROL })], plain: { to: [CAROL] } },
  { what: "an own mail to someone and the owner", thread: [own({ to: `${BOB}, ${ME}` })], plain: { to: [BOB] } },
  { what: "an own mail with Cc people", thread: [own({ to: `${BOB}, ${DAN}`, cc: `${CAROL}, Bob@Example.test, ${ME}` })], plain: { to: [BOB, DAN] }, all: { to: [BOB, DAN], cc: [CAROL] } },
  { what: "an own mail to the owner with someone in Cc", thread: [own({ to: ME, cc: BOB })], plain: { to: [BOB] } },
  { what: "an own mail to the owner with someone in Cc, after another mail", thread: [{ from: DAN, to: ME }, own({ to: ME, cc: `${ME}, ${BOB}, ${CAROL}, BOB@example.test` })], plain: { to: [BOB, CAROL] } },
  { what: "an own mail with only Cc people", thread: [own({ cc: BOB })], plain: { to: [BOB] } },

  { what: "an own mail to a name without an address", thread: [bob(), own({ to: "Sales Team" })], refused: /Sales Team/ },
  { what: "a mail the owner sent from another address", thread: [bob({ to: ALIAS }), { from: ALIAS, to: `Bob <${BOB}>`, cc: ME, in: "sent" }], plain: { to: [BOB] } },
  // Whether that address is the owner's or a manager's is unknown here, so it stays.
  { what: "an answer to such a mail", thread: [{ from: ALIAS, to: BOB, in: "sent" }, bob({ to: `${ALIAS}, ${ME}, ${CAROL}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [ALIAS, CAROL] } },
  { what: "a mail from an address the owner once sent from", thread: [{ from: ALIAS, to: BOB, in: "sent" }, { from: ALIAS, to: ME, cc: CAROL }], plain: { to: [ALIAS] }, all: { to: [ALIAS], cc: [CAROL] } },

  // A website form wrote from the owner's address, with the visitor as Reply-To.
  { what: "a form mail to the owner", thread: [{ from: ME, to: ME, replyTo: `Bob <${BOB}>` }], plain: { to: [BOB] }, note: FORM },
  { what: "a form mail that is in Sent too", thread: [own({ to: ME, replyTo: BOB })], plain: { to: [BOB] }, note: FORM },
  { what: "a form mail to the owner and a colleague", thread: [{ from: ME, to: `${ME}, ${CAROL}`, cc: `${DAN}, ${ME}`, replyTo: `${BOB}, ${ME}` }], plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL, DAN] }, note: FORM, plainNote: /not on this reply: "[^"]*carol@.*dan@/i },
  { what: "a form mail to another address of the owner", thread: [{ from: ME, to: ALIAS, replyTo: BOB }], plain: { to: [BOB] }, all: { to: [BOB], cc: [ALIAS] }, note: FORM },
  { what: "a form mail in Sent with the owner in Cc only", thread: [own({ cc: `${ME}, ${CAROL}`, replyTo: BOB })], plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL] }, note: FORM, plainNote: /carol@/ },
  // This cannot be told from mail the owner sent, so the result names the visitor.
  { what: "a form mail in Sent to another address of the owner", thread: [own({ to: ALIAS, replyTo: BOB })], plain: { to: [ALIAS] }, note: /^Your message asks for replies to "[^"]*bob@.*does not go there/ },
  { what: "a form mail that was answered", thread: [{ from: ME, to: ME, replyTo: BOB }, own({ to: BOB })], plain: { to: [BOB] } },
  { what: "a form mail before a note to self", thread: [{ from: DAN, to: ME }, { from: ME, to: ME, replyTo: BOB }, own({ to: ME })], answers: 1, plain: { to: [BOB] }, note: SKIPPED_FORM },
  { what: "a form mail before a Bcc only mail", thread: [{ from: ME, to: `${ME}, ${CAROL}`, replyTo: BOB }, own({ bcc: DAN })], answers: 0, plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL] }, note: SKIPPED_FORM, plainNote: /carol@/ },
  { what: "a form mail whose Reply-To is the owner", thread: [{ from: ME, to: ME, replyTo: ME }], plain: { to: [ME] } },
  { what: "a form mail whose Reply-To is a name without an address", thread: [{ from: ME, to: ME, replyTo: "Help Desk" }], refused: /Help Desk/ },
  { what: "an own mail to someone with a Reply-To", thread: [own({ to: CAROL, cc: ME, replyTo: LIST })], plain: { to: [CAROL] }, note: /^Your message asks for replies to "[^"]*list@/ },
  { what: "an own mail to someone who is its Reply-To too", thread: [own({ to: CAROL, cc: LIST, replyTo: LIST })], plain: { to: [CAROL] }, all: { to: [CAROL], cc: [LIST] }, plainNote: /^Your message asks for replies to/ },
  { what: "an own mail from another address that is its Reply-To", thread: [{ from: ALIAS, to: CAROL, replyTo: ALIAS, in: "sent" }], plain: { to: [CAROL] } },

  // The owner wrote last, to nobody else.
  { what: "a note to self after a mail from someone", thread: [bob({ cc: CAROL }), own({ to: ME })], answers: 0, plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL] }, note: SKIPPED },
  { what: "a Bcc only mail after a mail from someone", thread: [bob({ replyTo: LIST }), own({ bcc: DAN })], answers: 0, plain: { to: [LIST] }, note: SKIPPED },
  { what: "a mail to undisclosed recipients after a mail from someone", thread: [bob(), own({ to: NOBODY, bcc: DAN })], answers: 0, plain: { to: [BOB] }, note: SKIPPED },
  { what: "two own mails after mails from two people", thread: [bob(), { from: DAN, to: ME }, own({ to: CAROL }), own({ to: ME })], answers: 1, plain: { to: [DAN] }, note: SKIPPED },
  { what: "a note to self", thread: [own({ to: ME })], plain: { to: [ME] } },
  { what: "a note to self with the owner in Cc", thread: [own({ to: ME, cc: ME })], plain: { to: [ME] } },
  { what: "a note to self after an own mail", thread: [own({ to: BOB }), own({ to: ME })], plain: { to: [ME] } },
  { what: "a Bcc only mail after an own mail", thread: [own({ to: BOB, cc: CAROL }), own({ bcc: DAN })], answers: 0, plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL] }, note: SKIPPED },
  { what: "two Bcc only mails", thread: [own({ bcc: BOB }), own({ bcc: DAN })], refused: /only to Bcc addresses/ },
  { what: "a Bcc only mail after a note to self", thread: [own({ to: ME }), own({ bcc: DAN })], refused: /only to Bcc addresses/ },
  { what: "a Bcc only mail on its own", thread: [own({ bcc: DAN })], refused: /only to Bcc addresses/ },
  { what: "a Bcc only mail when the other mail is in Junk", thread: [bob({ in: "junk" }), own({ bcc: DAN })], refused: /only to Bcc addresses/ },

  // Which messages count.
  { what: "a newer mail in Junk", thread: [bob(), { from: "bob@examp1e-pay.test", to: ME, in: "junk" }], answers: 0, plain: { to: [BOB] }, note: /Junk|Spam/ },
  { what: "a newer mail in the bin", thread: [own({ to: ME, cc: BOB }), { from: DAN, to: ME, in: "bin" }], answers: 0, plain: { to: [BOB] }, note: /Deleted Items|Trash/ },
  { what: "a newer draft", thread: [bob(), own({ to: DAN, in: "drafts" })], answers: 0, plain: { to: [BOB] } },
  { what: "a note to self when the other mail is in Junk", thread: [bob({ in: "junk" }), own({ to: ME })], plain: { to: [ME] } },
  { what: "a whole thread in the bin", thread: [bob({ in: "bin" }), own({ to: `${ME}, ${CAROL}`, in: "bin" })], plain: { to: [CAROL] }, note: /whole thread|Every message/ },
  { what: "a whole thread in the bin and in Junk", thread: [{ from: DAN, to: ME, in: "bin" }, bob({ in: "junk" })], plain: { to: [BOB] }, note: /whole thread|Every message/ },
  { what: "a mail in the bin and a newer one in Junk", thread: [bob({ in: "bin" }), { from: DAN, to: ME, in: "junk" }], plain: { to: [DAN] }, note: /whole thread|Every message/ },
  { what: "a mail in Junk and a newer one in the bin", thread: [bob({ in: "junk" }), { from: DAN, to: ME, in: "bin" }], plain: { to: [DAN] }, note: /whole thread|Every message/ },
  { what: "a note to self in a whole thread in the bin", thread: [bob({ in: "bin" }), own({ to: ME, in: "bin" })], answers: 0, plain: { to: [BOB] }, note: /(whole thread|Every message).*Your own last message was skipped/ },
];

const EXCHANGE = "/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=CAROL";
const MY_EXCHANGE = "/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=OWNER";

// Only a Gmail message carries the header as it was written. Outlook reads the addresses itself.
const GMAIL_CASES: Case[] = [
  { what: "a group in Cc", thread: [bob({ cc: `Team: ${CAROL}, Dan <${DAN}>;` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL, DAN] } },
  { what: "a sender with the name in a comment", thread: [bob({ from: `${BOB} (Bob, Sales)` })], plain: { to: [BOB] } },
  { what: "a comment that holds another address", thread: [bob({ from: `Bob <${BOB}> (was <bob@old.test>)`, cc: `(was bob@old.test, now here) ${CAROL}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL] } },
  { what: "people split by semicolons", thread: [bob({ cc: `Carol <${CAROL}>; Dan <${DAN}>;` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [CAROL, DAN] } },
  { what: "undisclosed recipients in other forms", thread: [bob({ to: "Undisclosed recipients:", cc: "hidden: ;" })], plain: { to: [BOB] } },
  { what: "a Cc name with no address", thread: [bob({ cc: `"Carol", ${DAN}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN] }, allNote: /Left out, because there is no address here that can be used: "Carol"\./ },
  { what: "an Exchange address in Cc", thread: [bob({ cc: `Carol <${EXCHANGE}>, ${DAN}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN] }, allNote: /Left out.*Carol/ },
  { what: "a Cc address that is never closed", thread: [bob({ cc: `Carol <${CAROL}, Dan <${DAN}>` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN] }, allNote: /Left out.*carol@example\.test/ },
  { what: "two addresses in one Cc entry", thread: [bob({ cc: `Carol <${CAROL}> Dan <${DAN}>` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN] }, allNote: /Left out.*carol@example\.test/ },
  { what: "an own mail to a name with a loose bracket after a mail from someone", thread: [{ from: DAN, to: ME }, own({ to: `Bob :( <${BOB}>` })], plain: { to: [BOB] } },
  { what: "a sender with no address", thread: [bob({ from: `"Bob <${BOB}>"` })], refused: /no address to reply to/ },
  { what: "a sender with a comment that is never closed", thread: [bob({ from: `${BOB} (Bob` })], refused: /no address to reply to.*bob@example\.test/ },
];

const OUTLOOK_CASES: Case[] = [
  { what: "a sender with an Exchange address", thread: [bob({ from: `Carol <${EXCHANGE}>`, cc: DAN })], plain: { to: [EXCHANGE] }, all: { to: [EXCHANGE], cc: [DAN] } },
  { what: "an Exchange address in Cc", thread: [bob({ cc: `Carol <${EXCHANGE}>, ${DAN}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [EXCHANGE, DAN] } },
  { what: "an own mail to an Exchange address", thread: [bob(), own({ to: `Carol <${EXCHANGE}>` })], plain: { to: [EXCHANGE] } },
  { what: "an own mail sent with the owner's Exchange address", thread: [bob(), { from: MY_EXCHANGE, to: CAROL, in: "sent" }], plain: { to: [CAROL] } },
  // That address may be a manager's, as mail sent for them is in Sent Items too, so it stays.
  { what: "a mail to the owner's Exchange address", thread: [{ from: MY_EXCHANGE, to: BOB, in: "sent" }, bob({ to: `${MY_EXCHANGE.toLowerCase()}, ${DAN}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [MY_EXCHANGE.toLowerCase(), DAN] } },
  { what: "a Cc name with no address", thread: [bob({ cc: `Carol, ${DAN}` })], plain: { to: [BOB] }, all: { to: [BOB], cc: [DAN] }, allNote: /Left out.*"Carol"/ },
];

type Drafted = { to: string[]; cc: string[]; answered: string };
interface Provider {
  thread: string;
  link: () => Promise<unknown>;
  load: (thread: Mail[]) => void;
  /** What is on the stored draft, or null when none was made. */
  draft: () => Drafted | null;
  calls: () => number;
}

const day = (i: number) => String(10 + i);

const gmail: Provider = {
  thread: "t1",
  link: () => seed(ME),
  load: (thread) => {
    const label = { sent: "SENT", junk: "SPAM", bin: "TRASH", drafts: "DRAFT" };
    fake.mailboxes[ME] = [
      thread.map((m, i) => {
        const g = gmailMessage({ id: `m${i}`, threadId: "t1", from: m.from, to: m.to ?? "", cc: m.cc, subject: "Plan", body: "x", messageId: `<m${i}@example.test>`, labels: [m.in ? label[m.in] : "INBOX"], date: `${day(i)} Nov 2026 09:00:00 +0000` });
        if (m.replyTo) g.payload.headers.push({ name: "Reply-To", value: m.replyTo });
        if (m.bcc) g.payload.headers.push({ name: "Bcc", value: m.bcc });
        return g;
      }),
    ];
  },
  draft: () => {
    const post = fake.calls.find((c) => c.path === "drafts" && c.method === "POST");
    if (!post) return null;
    const line = (name: string) => new RegExp(`^${name}: (.*)\r$`, "m").exec(rawOf(post as { body: unknown }))?.[1] ?? "";
    return { to: splitAddresses(line("To")), cc: splitAddresses(line("Cc")), answered: line("In-Reply-To") };
  },
  calls: () => fake.calls.length,
};

const outlook: Provider = {
  thread: "t1",
  link: async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await stub().upsertAccount({ sub: `ms:id-${ME}`, email: ME, refreshToken: `msrt-${ME}`, scopes: [...MS_BASE_SCOPES, MS_SCOPES.settingsWrite], provider: "microsoft" });
  },
  load: (thread) => {
    const folder = { sent: "sentitems", junk: "junkemail", bin: "deleteditems", drafts: "drafts" };
    const list = (value?: string) => splitAddresses(value ?? "").map((address) => msMessage({ id: "", conv: "", from: address, to: "", subject: "", body: "" }).from!);
    msFake.mailboxes[ME] = thread.map((m, i) => ({
      ...msMessage({ id: `m${i}`, conv: "t1", from: m.from, to: "", subject: "Plan", body: "x", folder: m.in ? folder[m.in] : "inbox", isDraft: m.in === "drafts", date: `2026-11-${day(i)}T09:00:00Z` }),
      from: list(m.from)[0],
      toRecipients: list(m.to),
      ccRecipients: list(m.cc),
      replyTo: list(m.replyTo),
    }));
  },
  draft: () => {
    const d = msFake.mailboxes[ME].find((m) => m.id.startsWith("draft-"));
    if (!d) return null;
    expect(d.parentFolderId).toBe(FOLDER_IDS.drafts);
    const on = (list?: { emailAddress: { address: string } }[]) => (list ?? []).map((x) => x.emailAddress.address);
    const answered = msFake.calls.map((c) => /^messages\/(m\d+)\/createReply/.exec(c.path)?.[1]).find(Boolean);
    return { to: on(d.toRecipients), cc: on(d.ccRecipients), answered: `<${answered}@example.test>` };
  },
  calls: () => msFake.calls.length,
};

const zohoBox = () => zohoFake.mailbox(ME).messages;
let zohoCallsBefore = 0;
const zoho: Provider = {
  thread: "7",
  link: async () => {
    await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
    zohoFake.codes.zc = { zuid: 7700001, email: ME, scope: ZOHO_BASE_SCOPES.join(" ") };
    const r = await stub().linkZoho("zc", "https://example.com/zoho/callback", ZOHO_BASE_SCOPES, "au");
    if ("error" in r) throw new Error(r.error);
  },
  load: (thread) => {
    const folder = { sent: "sent", junk: "spam", bin: "trash", drafts: "drafts" } as const;
    zohoBox().push(...thread.map((m, i) => ({
      ...zohoMessage({ id: String(900 + i), thread: "7", folder: m.in ? folder[m.in] : "inbox", from: m.from, to: m.to ?? "", cc: m.cc, subject: "Plan", body: "x", date: `2026-11-${day(i)}T09:00:00Z`, headers: m.replyTo ? { "reply-to": m.replyTo } : {} }),
    })));
    zohoCallsBefore = zohoFake.calls.length;
  },
  draft: () => {
    const d = zohoBox().find((m) => m.folderId === ZOHO_FOLDER_IDS.drafts && !m.messageId.startsWith("90"));
    if (!d) return null;
    const on = (list: string) => list.split(",").map((x) => /&lt;(.*)&gt;/.exec(x)?.[1]).filter((x) => x !== undefined);
    return { to: on(d.toAddress), cc: on(d.ccAddress), answered: d.headers["In-Reply-To"].replace(/<90(\d)@.*/, "<m$1@example.test>") };
  },
  calls: () => zohoFake.calls.length - zohoCallsBefore,
};

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
});

async function check(provider: Provider, c: Case, reply_all: boolean, extra: Record<string, unknown> = {}) {
  await provider.link();
  provider.load(c.thread);
  const r = await stub().callTool("reply_draft", { account: "default", thread_id: provider.thread, body: "ok", reply_all, ...extra }, "https://example.com");
  expect(provider.calls()).toBeLessThanOrEqual(5);
  if (c.refused) {
    expect(r.ok, r.text).toBe(false);
    expect(r.text).toMatch(c.refused);
    expect(provider.draft()).toBeNull();
    return;
  }
  expect(r.ok, r.text).toBe(true);
  const { to, cc, note } = JSON.parse(r.text);
  const goes = { cc: [], ...((reply_all && c.all) || c.plain!) };
  expect({ to, cc }).toEqual(goes);
  expect(provider.draft()).toEqual({ ...goes, answered: `<m${c.answers ?? c.thread.length - 1}@example.test>` });
  const expected = [c.note, reply_all ? c.allNote : c.plainNote].filter((x) => x !== undefined);
  for (const e of expected) expect(note).toMatch(e);
  if (!expected.length) expect(note ?? "").not.toMatch(/Your own last message|website forms|Your message asks|Left out/);
}

describe.each([
  ["Gmail", gmail, {}],
  ["Outlook", outlook, {}],
  ["Outlook with an HTML body", outlook, { html_body: "<p>ok</p>" }],
  ["Zoho Mail", zoho, {}],
] as [string, Provider, Record<string, unknown>][])("who a reply goes to on %s", (_name, provider, extra) => {
  describe.each([false, true])("with reply_all %s", (reply_all) => {
    it.each(CASES)("$what", (c) => check(provider, c, reply_all, extra));
  });
});

describe.each([false, true])("addresses only one provider returns, with reply_all %s", (reply_all) => {
  it.each(GMAIL_CASES)("Gmail: $what", (c) => check(gmail, c, reply_all));
  it.each(OUTLOOK_CASES)("Outlook: $what", (c) => check(outlook, c, reply_all));
});

describe("the recipients Outlook is given", () => {
  const reply = (extra: Record<string, unknown> = {}) => stub().callTool("reply_draft", { account: "default", thread_id: "t1", body: "ok", ...extra }, "https://example.com");
  const drafts = () => msFake.mailboxes[ME].filter((m) => m.isDraft);
  let realFetch: typeof fetch;
  beforeEach(async () => {
    realFetch = globalThis.fetch;
    await outlook.link();
    outlook.load([bob({ from: `Carol <${EXCHANGE}>` })]);
  });
  afterEach(() => {
    globalThis.fetch = realFetch;
  });
  // Answers these methods on the new draft with 400.
  const refuse = (...methods: string[]) => {
    globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
      const req = new Request(input, init);
      return methods.includes(req.method) && req.url.includes("/messages/draft-") ? Response.json({ error: { message: `${req.method} refused` } }, { status: 400 }) : realFetch(req);
    };
  };

  it("are the ones it returned, unchanged", async () => {
    const from = { emailAddress: { name: "Carol", address: EXCHANGE, routingType: "EX" } };
    msFake.mailboxes[ME][0].from = from;
    expect((await reply()).ok).toBe(true);
    expect(drafts()[0].toRecipients).toEqual([from]);
  });

  it.each([{}, { html_body: "<p>ok</p>" }])("leave no draft behind when they are refused, with %j", async (extra) => {
    refuse("PATCH");
    const r = await reply(extra);
    expect(r).toMatchObject({ ok: false, text: "Microsoft Graph error 400: PATCH refused" });
    expect(drafts()).toEqual([]);
  });

  it("are reported as wrong when they are refused and the draft cannot be deleted", async () => {
    refuse("PATCH", "DELETE");
    const r = await reply();
    expect(r.ok).toBe(false);
    expect(r.text).toMatch(/draft with the wrong recipients is in Drafts.*PATCH refused/);
    expect(drafts()).toHaveLength(1);
  });
});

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

describe("reading one address", () => {
  it.each(TRICKS)("bareAddress reads %j as %s", (header, address) => {
    expect(bareAddress(header)).toBe(address);
  });

  it.each(['"unterminated <real@good.test>', "Real :( <real@good.test>", '5" Real <real@good.test>'])("bareAddress reads %j, where a quote or bracket is part of the name", (header) => {
    expect(bareAddress(header)).toBe("real@good.test");
  });

  it.each(['"<evil@bad.test>"', "(<evil@bad.test>)"])("finds no address in %j", (header) => {
    expect(bareAddress(header)).toBe("");
  });
});

describe("group syntax in received address headers", () => {
  const read = (value: string) => mailboxes(value).map((a) => a.address).filter(isAddrSpec);
  it.each([
    ["undisclosed-recipients:;", []],
    ["undisclosed-recipients: ;", []],
    ["Team: carol@example.test, dan@example.test;", ["carol@example.test", "dan@example.test"]],
    ['"The Team": Carol <carol@example.test>, dan@example.test;, eve@example.test', ["carol@example.test", "dan@example.test", "eve@example.test"]],
    ["A: a@example.test; , B: b@example.test;", ["a@example.test", "b@example.test"]],
    // Inside quotes, comments and angle brackets a colon or semicolon means nothing.
    ['"Team: <evil@bad.test>;" <real@good.test>', ["real@good.test"]],
    ["Real (Team: evil@bad.test;) <real@good.test>", ["real@good.test"]],
    ['"x" <real@good.test> (;)', ["real@good.test"]],
    ["Support: Acme <help@acme.test>", ["help@acme.test"]],
    ["a@example.test; b@example.test", ["a@example.test", "b@example.test"]],
    ["<undisclosed-recipients:;>", []],
    ["Alert: Disk full; check <ops@example.test>", ["ops@example.test"]],
    ["Team: a@example.test; (all of us)", ["a@example.test"]],
  ])("reads %j", (header, out) => {
    expect(read(header)).toEqual(out);
  });

  it.each(["boss@corp.test: evil@bad.test;", "Team: carol@example.test", ":carol@example.test;"])("takes no address out of the malformed %j, and keeps it to be named", (header) => {
    expect(read(header)).toEqual([]);
    expect(mailboxes(header).map((a) => a.text)).toEqual([header.replace(/;$/, "")]);
  });

  it("never turns text from a quoted name or a comment into an address", () => {
    const bits = ["Team", " ", ":", ";", ",", '"', "(", ")", "<", ">", "\\", "a@good.test"];
    let seed = 7;
    const pick = (n: number) => (seed = (seed * 48271) % 2147483647) % n;
    for (let i = 0; i < 4000; i++) {
      const noise = Array.from({ length: pick(12) }, () => bits[pick(bits.length)]).join("");
      const quoted = `"${noise.replace(/(["\\])/g, "\\$1")} <evil@bad.test>"`;
      const comment = `(${noise.replace(/([()\\])/g, "\\$1")} evil@bad.test)`;
      for (const header of [`Team: ${quoted} <real@good.test>;`, `${comment} Team: real@good.test;`, `${quoted} <real@good.test> ${comment}`]) {
        expect(read(header), header).toEqual(["real@good.test"]);
      }
    }
  });
});

describe("update_draft on a Gmail draft", () => {
  const update = async (to: string) => {
    await gmail.link();
    fake.draftBody = { ...fake.draftBody, headers: [{ name: "To", value: to }, { name: "Subject", value: "Plan" }] };
    const r = await stub().callTool("update_draft", { account: "default", draft_id: "d1", body: "new" }, "https://example.com");
    const put = fake.calls.find((c) => c.method === "PUT");
    return { ok: r.ok, text: r.text, to: put && /^To: (.*)\r$/m.exec(rawOf(put as { body: unknown }).replace(/\r\n(?=[ \t])/g, ""))?.[1] };
  };

  it.each([
    [`"Bob <bob@old.test>" <${BOB}>, "Carol <Accounts>" <${CAROL}>`, `"Bob <bob@old.test>" <${BOB}>, "Carol <Accounts>" <${CAROL}>`],
    [`Team: ${CAROL}, Dan <${DAN}>;`, `${CAROL}, "Dan" <${DAN}>`],
    [`Bob :( <${BOB}>`, `"Bob :(" <${BOB}>`],
  ])("keeps the people in %s", async (written, to) => expect(await update(written)).toMatchObject({ ok: true, to }));

  it.each([[`"Carol", ${BOB}`, "Carol"], [`Carol <${CAROL}> Dan <${DAN}>`, CAROL]])("is refused and names who would be lost, for %s", async (written, lost) => {
    const r = await update(written);
    expect(r).toMatchObject({ ok: false, to: undefined });
    expect(r.text).toContain(lost);
  });
});
