// One table of threads and who a reply to each goes to, run against every provider. The addresses are read from the draft that was stored.
import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, gmailMessage, installFake, rawOf } from "./fake-google";
import { FOLDER_IDS, MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_FOLDER_IDS, zohoFake, zohoMessage } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { MS_BASE_SCOPES, MS_SCOPES } from "../src/microsoft";
import { splitAddresses } from "../src/tool-common";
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
const bob = (m: Omit<Mail, "from"> = {}): Mail => ({ from: `Bob <${BOB}>`, to: ME, ...m });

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
  { what: "a note to self in a whole thread in the bin", thread: [bob({ in: "bin" }), own({ to: ME, in: "bin" })], answers: 0, plain: { to: [BOB] }, note: /(whole thread|Every message).*Your own last message was skipped/ },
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

describe.each([
  ["Gmail", gmail, {}],
  ["Outlook", outlook, {}],
  ["Outlook with an HTML body", outlook, { html_body: "<p>ok</p>" }],
  ["Zoho Mail", zoho, {}],
] as [string, Provider, Record<string, unknown>][])("who a reply goes to on %s", (_name, provider, extra) => {
  describe.each([false, true])("with reply_all %s", (reply_all) => {
    it.each(CASES)("$what", async (c) => {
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
    });
  });
});
