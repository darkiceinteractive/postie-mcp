// Access that is taken away while a call runs: what still goes out, and what the user is told about a change that had already begun.
import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { HttpResponse, http } from "msw";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { officeTemplate } from "../src/office-templates";
import type { Provider } from "../src/tools";
import { fake, gmailMessage, OWNER, useHandlers } from "./fake-google";
import { msDriveItem, msEvent, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_FOLDER_IDS, zohoFake, zohoMessage } from "./fake-zoho";
import { ALIAS, BASE_URL, catalog, emailOf, installCounter, link, saveClients, universe } from "./gate-fixture";
import { seed, stub } from "./helpers";
import { authorize, rpc, send } from "./mcp-client";

type Args = Record<string, unknown>;
type Answer = Response | undefined | void;
// `before` may answer in place of the fake. `after` runs once the fake has answered.
let before: ((req: Request) => Promise<Answer> | Answer) | undefined;
let after: ((req: Request, res: Response) => Promise<Answer> | Answer) | undefined;
const seen: string[] = [];
const HOOK = "https://receiver.test/events";
const delivered: { data?: { account?: string } }[] = [];
useHandlers(http.post(HOOK, async ({ request }) => {
  const body = await request.json() as { type?: string; challenge?: string };
  if (body.type === "verification") return HttpResponse.json({ challenge: body.challenge });
  delivered.push(body as object);
  return new HttpResponse(null, { status: 204 });
}));

beforeAll(() => {
  installCounter();
  const inner = globalThis.fetch;
  globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const req = new Request(input, init);
    seen.push(`${req.method} ${req.url}`);
    const early = await before?.(req.clone());
    if (early) return early;
    const copy = req.clone();
    const res = await inner(req);
    return (await after?.(copy, res)) || res;
  };
});
beforeEach(async () => {
  before = after = undefined;
  fake.reset(); msFake.reset(); zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
  await saveClients();
  seen.length = 0;
});

const call = async (name: string, args: Args) => {
  const r = await stub().callTool(name, { account: ALIAS, ...args }, BASE_URL);
  return { ...r, json: r.ok ? JSON.parse(r.text) : undefined };
};
const ok = async (name: string, args: Args) => {
  const r = await call(name, args);
  expect(r.ok, r.text).toBe(true);
  return r.json;
};
let sub = "";
/** Links an account with every permission and every switch on. */
async function linked(provider: Provider) {
  ({ sub } = await link(provider, universe(provider)));
  for (const group of Object.keys(catalog.groups)) await stub().setSwitch(sub, { group } as never, true);
  if (provider === "zoho") zohoFake.mailbox(emailOf(provider));
  if (provider === "google") fake.calendars[emailOf(provider)] = [{ id: emailOf(provider), summary: "Main", primary: true, accessRole: "owner", timeZone: "UTC", events: [] }] as never;
}
const off = (target: { tool: string } | { group: string }) => stub().setSwitch(sub, target as never, false);
/** Runs `act` once, right after the first request that matches has been answered. */
const onceAfter = (match: RegExp, act: () => Promise<unknown>, answer?: () => Response) => {
  let done = false;
  after = async (req) => {
    if (done || !match.test(`${req.method} ${req.url}`)) return;
    done = true;
    await act();
    return answer?.();
  };
};
const since = (match: RegExp) => seen.slice(seen.findIndex((s) => match.test(s)) + 1);
const TOKEN = /oauth\.test\/token|mslogin\.test|zohoaccounts\.test/;

const PARTLY = "The change may have been made in part.";
const refusal = (name: string) => `Refused for ${ALIAS}: ${name} is switched off for this account`;
/** The three things a user must read when a change was stopped part way. */
function expectPartly(text: string, tool: string, known: string | RegExp) {
  expect(text).toMatch(known);
  expect(text).toContain(PARTLY);
  expect(text).toContain(`The rest was stopped: ${refusal(tool)}`);
  expect(text.split(refusal(tool))).toHaveLength(2);
}

const file = (id: string) => ({ id, type: "files", attributes: { name: "n.txt", type: "file", library_id: "lib", storage_info: { size_in_bytes: 5 }, created_time_in_millisecond: 1, modified_time_in_millisecond: 1 } });
const word = () => msDriveItem({ id: "doc-1", name: "E.docx", bytes: officeTemplate("word"), mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });

describe("a change that had begun when access was taken away", () => {
  const task = async () => {
    const { task: t } = await ok("create_task", { title: "x" });
    return { list_id: t.list_id, task_id: t.id };
  };
  const contact = async () => ({ contact_id: (await ok("create_contact", { given_name: "Ada", emails: ["ada@example.test"] })).contact.id });
  const cases: [Provider, string, () => Promise<Args>, RegExp, RegExp][] = [
    ["google", "share_file", async () => ({ file_id: (await ok("upload_file", { name: "n.txt", content: "h" })).file.id, with: ["a@example.test", "b@example.test"] }), /^POST .*\/permissions/, /^Shared with a@example\.test but not with b@example\.test\. /],
    ["google", "rename_task_list", async () => ({ list_id: (await ok("create_task_list", { name: "L" })).list.id, name: "M" }), /^PATCH .*\/lists\//, /Check it before trying again/],
    ["microsoft", "update_task", async () => ({ ...(await task()), title: "y" }), /^PATCH /, /Check it before trying again/],
    ["microsoft", "complete_task", task, /^PATCH /, /Check it before trying again/],
    ["zoho", "update_task", async () => ({ ...(await task()), title: "y" }), /^PUT /, /^Zoho accepted the task changes, but the updated task could not be read/],
    ["zoho", "complete_task", task, /^PUT /, /^Zoho accepted the status change, but the updated task could not be read/],
    ["zoho", "create_contact", async () => ({ given_name: "Ada", emails: ["ada@example.test"] }), /^POST .*\/contacts\?/, /^Zoho created contact \d+, but it could not be read back/],
    ["zoho", "update_contact", async () => ({ ...(await contact()), company: "E" }), /^PUT /, /^Zoho accepted the change to contact \d+, but it could not be verified/],
  ];
  it.each(cases)("%s %s says so, with what is known about it", async (provider, tool, prepare, change, known) => {
    await linked(provider);
    const args = await prepare();
    seen.length = 0;
    onceAfter(change, () => off({ tool }));
    const r = await call(tool, args);
    expect(r.ok).toBe(false);
    expectPartly(r.text, tool, known);
    expect(since(change)).toEqual([]);
  });

  it("zoho share_file says how many people were given access", async () => {
    await linked("zoho");
    before = async (req) => {
      if (req.url.endsWith("/files/f1")) return Response.json({ data: file("f1") });
      if (!req.url.endsWith("/permissions")) return;
      const { data } = await req.json() as { data: { attributes: object } };
      await off({ group: "share" });
      return Response.json({ data: { id: "p", type: "permissions", attributes: data.attributes } });
    };
    const r = await call("share_file", { file_id: "f1", with: ["a@example.test", "b@example.test"] });
    expectPartly(r.text, "share_file", /^Zoho sharing stopped after 1 confirmed shares/);
  });

  it("zoho upload_file does not read as refused once the file is there", async () => {
    await linked("zoho");
    before = async (req) => {
      if (/\/files\/folder(\/|$)|\/files\/lib$/.test(req.url)) return Response.json({ data: { ...file("folder"), attributes: { ...file("folder").attributes, type: "folder" } } });
      if (!req.url.endsWith("/upload")) return;
      await off({ tool: "upload_file" });
      return Response.json({ data: [{ attributes: { resource_id: "new1" } }] });
    };
    const r = await call("upload_file", { parent_id: "folder", name: "n.txt", content: "hello" });
    expectPartly(r.text, "upload_file", /Check it before trying again/);
  });

  it("google create_document names the document that was made without its text", async () => {
    await linked("google");
    before = async (req) => {
      if (req.method !== "POST" || !req.url.endsWith("/v1/documents")) return;
      await off({ tool: "create_document" });
      return Response.json({ documentId: "doc1", title: "T", revisionId: "r1" });
    };
    const r = await call("create_document", { title: "T", text: "hello" });
    expectPartly(r.text, "create_document", /^Document doc1 was created, but its text was not confirmed/);
  });

  it("says so when the account was removed as well", async () => {
    await linked("microsoft");
    const args = await task();
    onceAfter(/^PATCH /, () => stub().removeAccount(sub));
    expect((await call("complete_task", args)).text).toBe(`${PARTLY} Check it before trying again. The rest was stopped: Account was removed`);
  });

  it("microsoft reply_draft names the draft it could not tidy up", async () => {
    await linked("microsoft");
    msFake.mailboxes[emailOf("microsoft")] = [msMessage({ id: "m1", conv: "c1", from: "al@example.test", to: emailOf("microsoft"), subject: "S", body: "b" })];
    onceAfter(/^PATCH /, () => off({ tool: "reply_draft" }), () => Response.json({ error: { message: "busy" } }, { status: 500 }));
    const r = await call("reply_draft", { thread_id: "c1", body: "r" });
    expectPartly(r.text, "reply_draft", /^A draft with the wrong recipients is in Drafts and could not be deleted\. Delete it in Outlook\. The recipients could not be set: busy\. /);
  });
});

describe("a change that had not begun stays refused", () => {
  const plain = new RegExp(`^${refusal("")}`.replace("Refused for restricted:  is", "Refused for restricted: \\S+ is"));
  const reply = async () => {
    msFake.mailboxes[emailOf("microsoft")] = [msMessage({ id: "m1", conv: "c1", from: "al@example.test", to: emailOf("microsoft"), subject: "S", body: "b" })];
    return { thread_id: "c1", body: "r" };
  };
  it.each([
    ["microsoft", "reply_draft", reply, /\$batch$/, /createReply/],
    ["microsoft", "upload_file", async () => ({ name: "n.txt", content: "hello" }), /createUploadSession$/, /upload\.test/],
    ["zoho", "complete_task", async () => { const { task: t } = await ok("create_task", { title: "x" }); return { list_id: t.list_id, task_id: t.id }; }, /^GET .*\/tasks\/me/, /^PUT /],
  ] as [Provider, string, () => Promise<Args>, RegExp, RegExp][])("%s %s after a request that only asks", async (provider, tool, prepare, asks, change) => {
    await linked(provider);
    const args = await prepare();
    seen.length = 0;
    onceAfter(asks, () => off({ tool }));
    const r = await call(tool, args);
    expect(r.text).toMatch(plain);
    expect(r.text).not.toContain(PARTLY);
    expect(seen.filter((s) => change.test(s))).toEqual([]);
  });

  it.each([["google", 401], ["google", 429], ["microsoft", 401], ["microsoft", 429], ["zoho", 401]] as [Provider, number][])("%s create_label that the provider turned away with %i", async (provider, status) => {
    await linked(provider);
    onceAfter(/^POST .*(labels|masterCategories)$/, () => off({ tool: "create_label" }), () => Response.json({ error: { message: "no" } }, { status, headers: { "retry-after": "0" } }));
    const r = await call("create_label", { name: "Lx" });
    expect(r.text).toMatch(plain);
    expect(r.text).not.toContain(PARTLY);
  });
});

describe("Microsoft transfers to an address without a token", () => {
  const upload = (name: string, args: Args): [string, Args, RegExp, RegExp] => [name, args, /createUploadSession$/, /upload\.test/];
  const download = (name: string, args: Args): [string, Args, RegExp, RegExp] => [name, args, /\/content(\?|$)/, /download\.test/];
  const cases = [
    upload("upload_file", { name: "n.txt", content: "hello" }),
    upload("create_document", { title: "Doc" }),
    upload("create_presentation", { title: "Deck" }),
    upload("create_workbook", { title: "Book" }),
    upload("append_document_text", { document_id: "doc-1", text: "hi" }),
    download("read_file", { file_id: "doc-1" }),
    download("read_document", { document_id: "doc-1" }),
    download("export_document", { document_id: "doc-1", format: "pdf" }),
    download("export_workbook", { workbook_id: "book-1", format: "xlsx" }),
  ];
  beforeEach(async () => {
    await linked("microsoft");
    const book = msDriveItem({ id: "book-1", name: "B.xlsx", bytes: officeTemplate("word"), mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    msFake.drives[emailOf("microsoft")] = [word(), book];
  });

  it.each(cases)("%s works, and stops when the tool is switched off or the account removed", async (tool, args, asks, transfer) => {
    // The fake answers /content of an export with the bytes, so the redirect is made here.
    before = (req) => {
      if (/\/content(\?|$)/.test(req.url)) return new Response(null, { status: 302, headers: { location: "https://download.test/x" } });
      if (req.url === "https://download.test/x") return new Response(new Uint8Array(officeTemplate("word")));
    };
    seen.length = 0;
    await ok(tool, args);
    expect(seen.filter((s) => transfer.test(s))).toHaveLength(1);

    const answered = before;
    const withdraw = async (act: () => Promise<unknown>) => {
      seen.length = 0;
      let done = false;
      before = async (req) => {
        const res = await answered(req);
        if (!done && asks.test(req.url) && res) { done = true; await act(); }
        return res;
      };
      onceAfter(asks, act);
      const r = await call(tool, { ...args, ...("name" in args ? { name: "o.txt" } : {}), ...("title" in args ? { title: "Other" } : {}) });
      expect(seen.filter((s) => transfer.test(s))).toEqual([]);
      return r;
    };
    const r = await withdraw(() => off({ tool }));
    expect(r.text.startsWith(refusal(tool)), r.text).toBe(true);
    await stub().setSwitch(sub, { tool }, true);
    expect((await withdraw(() => stub().removeAccount(sub))).text).toBe("Account was removed");
  });
});

describe("token requests after access was taken away", () => {
  it.each([
    ["google", { error: { code: 401, message: "Invalid Credentials" } }],
    ["microsoft", { error: { message: "expired" } }],
    ["zoho", { data: { errorCode: "INVALID_OAUTHTOKEN" }, status: { code: 401 } }],
  ] as [Provider, object][])("%s asks for no new token", async (provider, body) => {
    await linked(provider);
    let refused = 0;
    after = async (req) => {
      if (TOKEN.test(req.url) || refused++) return;
      await off({ tool: "list_labels" });
      return Response.json(body, { status: 401 });
    };
    const r = await call("list_labels", {});
    expect(r.text.startsWith(refusal("list_labels")), r.text).toBe(true);
    expect(seen.filter((s) => TOKEN.test(s))).toHaveLength(1);
    expect(seen).toHaveLength(2);
  });
});

describe("a permission check after a refused request", () => {
  it("asks for no token either", async () => {
    await linked("microsoft");
    after = async (req, res) => {
      if (TOKEN.test(req.url)) return Response.json({ ...await res.json() as object, expires_in: 30 });
      await off({ tool: "list_labels" });
      return Response.json({ error: { code: "ErrorAccessDenied", message: "Access is denied." } }, { status: 403 });
    };
    expect((await call("list_labels", {})).ok).toBe(false);
    expect(seen.filter((s) => TOKEN.test(s))).toHaveLength(1);
  });
});

describe("the Invites switch turned off during a call", () => {
  const when = { start: "2026-12-18T09:00:00Z", end: "2026-12-18T10:00:00Z", timezone: "UTC" };
  const needsInvites = (tool: string) => `Refused for ${ALIAS}: ${tool} needs the Invites switch, which is off for this account`;
  const changes = () => seen.filter((s) => !TOKEN.test(s) && !s.startsWith("GET"));
  const event = (provider: Provider, guests: string[]) => {
    const me = emailOf(provider);
    if (provider === "google") fake.calendars[me][0].events = [{ id: "ev", summary: "S", start: { dateTime: when.start }, end: { dateTime: when.end }, organizer: { email: me, self: true }, attendees: guests.map((email) => ({ email })) }] as never;
    else msFake.events[me] = [msEvent({ id: "ev", subject: "S", start: when.start, end: when.end, organizer: me, attendees: guests.map((email) => ({ email })) })];
  };

  it.each(["google", "microsoft", "zoho"] as const)("%s: no guest is invited", async (provider) => {
    await linked(provider);
    onceAfter(TOKEN, () => off({ group: "invite" }));
    const r = await call("create_event", { title: "Ev", ...when, attendees: ["guest@example.test"], ...(provider === "zoho" ? { calendar_id: "main" } : {}) });
    expect(r.text).toBe(needsInvites("create_event"));
    expect(changes()).toEqual([]);
  });

  it.each([["google", "update_event"], ["google", "delete_event"], ["microsoft", "update_event"], ["microsoft", "delete_event"]] as const)("%s %s: guests are not told, and an event without guests goes on", async (provider, tool) => {
    await linked(provider);
    const args = { event_id: "ev", ...(tool === "update_event" ? { title: "New" } : {}) };
    event(provider, ["guest@example.test"]);
    onceAfter(/./, () => off({ group: "invite" }));
    expect((await call(tool, args)).text).toBe(needsInvites(tool));
    expect(changes()).toEqual([]);

    await stub().setSwitch(sub, { group: "invite" }, true);
    await abortAllDurableObjects();
    event(provider, []);
    onceAfter(/./, () => off({ group: "invite" }));
    expect((await call(tool, args)).ok).toBe(true);
    expect(changes()).toHaveLength(1);
  });

  it("the change stops when the tool is switched off while the guests are looked up", async () => {
    await linked("microsoft");
    event("microsoft", []);
    let gets = 0;
    after = async (req) => {
      if (TOKEN.test(req.url)) await off({ group: "invite" });
      else if (req.method === "GET" && ++gets === 1) await off({ tool: "delete_event" });
    };
    expect((await call("delete_event", { event_id: "ev" })).text.startsWith(refusal("delete_event"))).toBe(true);
    expect(changes()).toEqual([]);
  });
});

describe("the Share switch turned off during a call", () => {
  const needsShare = (tool: string) => `Refused for ${ALIAS}: that folder is shared with other people or owned by someone else, so ${tool} needs the Share switch, which is off for this account`;

  it.each(["google", "microsoft"] as const)("%s: nothing is put into a shared folder", async (provider) => {
    await linked(provider);
    const file_id = (await ok("upload_file", { name: "n.txt", content: "h" })).file.id;
    const folder_id = (await ok("create_folder", { name: "F" })).file.id;
    const drive = (provider === "google" ? fake.drive : msFake.drives)[emailOf(provider)] as { id: string; shared?: unknown }[];
    drive.find((x) => x.id === folder_id)!.shared = provider === "google" ? true : { scope: "users" };
    for (const [tool, args] of [["move_file", { file_id, folder_id }], ["upload_file", { name: "o.txt", content: "h", parent_id: folder_id }], ["create_folder", { name: "G", parent_id: folder_id }]] as const) {
      await stub().setSwitch(sub, { group: "share" }, true);
      seen.length = 0;
      onceAfter(/./, () => off({ group: "share" }));
      expect((await call(tool, args)).text).toBe(needsShare(tool));
      expect(seen.filter((s) => !s.startsWith("GET") && !s.endsWith("createUploadSession"))).toEqual([]);
    }
  });

  it("a folder of the account's own is not affected", async () => {
    await linked("google");
    const file_id = (await ok("upload_file", { name: "n.txt", content: "h" })).file.id;
    const folder_id = (await ok("create_folder", { name: "F" })).file.id;
    onceAfter(/./, () => off({ group: "share" }));
    expect((await call("move_file", { file_id, folder_id })).ok).toBe(true);
  });
});

describe("new mail and an account that is withdrawn on the way", () => {
  type Checked = { messages: { account: string; headers: string }[]; cursor: string; errors?: { account: string; error: string }[] };
  const HOSTS = /gmail\.test|graph\.test|zohomail\.test/;
  const put = (provider: Provider) => {
    const me = emailOf(provider), date = new Date(Date.now() - 60_000).toISOString();
    const m = { id: "7001", from: "al@example.test", to: me, subject: "secret", body: "b", date };
    if (provider === "google") fake.mailboxes[me] = [[gmailMessage({ ...m, threadId: "t1", messageId: "<m1@example.test>" })]];
    if (provider === "microsoft") msFake.mailboxes[me] = [msMessage({ ...m, conv: "c1" })];
    if (provider === "zoho") zohoFake.mailbox(me).messages.push(zohoMessage({ ...m, thread: "9001" }));
  };
  const check = async (args: Args): Promise<Checked> => ok("check_new_mail", args);
  const relink = async (provider: Provider) => { await stub().removeAccount(sub); await link(provider, universe(provider)); };

  for (const provider of ["google", "microsoft", "zoho"] as const) {
    it.each([
      ["the tool is switched off", () => off({ tool: "check_new_mail" }), refusal("check_new_mail"), () => stub().setSwitch(sub, { tool: "check_new_mail" }, true)],
      ["Read is switched off", () => off({ group: "read" }), refusal("check_new_mail"), () => stub().setSwitch(sub, { group: "read" }, true)],
      ["the account is removed", () => stub().removeAccount(sub), "Account was removed", () => link(provider, universe(provider))],
      ["the account is replaced", () => relink(provider), "Account was removed", async () => {}],
    ] as [string, () => Promise<unknown>, string, () => Promise<unknown>][])(`${provider}: nothing is read once %s, and the mail comes later`, async (_what, act, error, undo) => {
      await linked(provider);
      put(provider);
      seen.length = 0;
      onceAfter(TOKEN, act);
      const r = await check({ since_minutes: 60 });
      expect(seen.filter((s) => HOSTS.test(s))).toEqual([]);
      expect(r).toMatchObject({ messages: [], errors: [{ account: ALIAS, error: expect.stringContaining(error) }] });

      after = undefined;
      await undo();
      const next = await check({ cursor: r.cursor });
      expect(next.errors).toBeUndefined();
      expect(next.messages.map((m) => m.headers)).toEqual([expect.stringContaining("Subject: secret")]);
    });
  }

  const two = async () => {
    const [a, b] = [await seed("a@example.test"), await seed("b@example.test")];
    for (const n of ["a", "b"]) fake.mailboxes[`${n}@example.test`] = [[gmailMessage({ id: `m${n}`, threadId: `t${n}`, messageId: `<${n}@example.test>`, from: "Al <al@example.test>", to: `${n}@example.test`, subject: `for ${n}`, body: "b", date: new Date(Date.now() - 60_000).toUTCString() })]];
    seen.length = 0;
    return { a, b };
  };
  // While a's listing is on its way back, and once a has been read but b has not.
  it.each([["its listing", /messages\?/, 0], ["its last read", /messages\/ma\?/, 1]] as const)("only the others answer when one goes after %s", async (_what, when, reads) => {
    const { a } = await two();
    let release = () => {};
    const gone = new Promise<void>((done) => { release = done; });
    before = async (req) => { if (/messages\/mb\?/.test(req.url)) await gone; };
    after = async (req) => {
      if (!when.test(req.url) || !req.headers.get("authorization")?.includes("a@example.test")) return;
      after = undefined;
      await stub().setSwitch(a.sub, { group: "read" }, false);
      release();
    };
    const r = await check({ account: "all", since_minutes: 60 });
    expect(seen.filter((s) => s.includes("/messages/ma?"))).toHaveLength(reads);
    expect(r.messages.map((m) => m.account)).toEqual(["b"]);
    expect(r.errors).toEqual([{ account: "a", error: expect.stringContaining("the Read switch is off") }]);

    before = after = undefined;
    await stub().setSwitch(a.sub, { group: "read" }, true);
    expect((await check({ account: "all", cursor: r.cursor })).messages.map((m) => m.account)).toEqual(["a"]);
  });

  it("a rename or a new permission on the way changes nothing", async () => {
    const { a } = await two();
    onceAfter(TOKEN, async () => { await stub().setAlias(a.sub, "z"); await seed("a@example.test"); });
    const r = await check({ account: "a", since_minutes: 60 });
    expect(r.errors).toBeUndefined();
    expect(r.messages).toHaveLength(1);
  });

  // A webhook follows the search tool, not check_new_mail.
  it.each([
    ["search is switched off", (s: string) => stub().setSwitch(s, { tool: "search" }, false), ["b"]],
    ["Read is switched off", (s: string) => stub().setSwitch(s, { group: "read" }, false), ["b"]],
    ["the account is removed", (s: string) => stub().removeAccount(s), ["b"]],
    ["check_new_mail is switched off", (s: string) => stub().setSwitch(s, { tool: "check_new_mail" }, false), ["a", "b"]],
  ] as [string, (s: string) => Promise<unknown>, string[]][])("a webhook round when %s", async (_what, act, accounts) => {
    const { a } = await two();
    const subscribed = await stub().subscribeEvents(OWNER, { name: "email.received", arguments: { account: "all" }, delivery: { url: HOOK, mode: "webhook", secret: "whsec_" + btoa(crypto.randomUUID()) } });
    expect(subscribed).toHaveProperty("result");
    for (const n of ["a", "b"]) fake.mailboxes[`${n}@example.test`][0][0].internalDate = String(Date.now() + 1000);
    delivered.length = 0;
    after = async (req) => {
      if (!/messages\?/.test(req.url) || !req.headers.get("authorization")?.includes("a@example.test")) return;
      after = undefined;
      await act(a.sub);
    };
    await stub().runEvents();
    expect(delivered.map((d) => d.data?.account).sort()).toEqual(accounts);
    expect(seen.some((s) => s.includes("/messages/ma?"))).toBe(accounts.includes("a"));
    const [state] = await stub().listEventSubscriptions();
    if (accounts.includes("a")) return expect(state.lastError).toBeNull();
    if (_what === "the account is removed") return expect(state.lastError).toBeNull();
    expect(state.lastError).toBe("Could not check mail for: a");
    await stub().setSwitch(a.sub, { tool: "search" }, true);
    await stub().setSwitch(a.sub, { group: "read" }, true);
    await stub().runEvents();
    expect(delivered.map((d) => d.data?.account)).toEqual(["b", "a"]);
  });
});

describe("an account that is removed and linked again during a call", () => {
  const task = async () => {
    const { task: t } = await ok("create_task", { title: "x" });
    return { list_id: t.list_id, task_id: t.id };
  };
  const changed = () => seen.filter((s) => /^(PATCH|PUT) /.test(s));

  it.each(["microsoft", "google", "zoho"] as const)("%s: the change does not go out over the new link", async (provider) => {
    await linked(provider);
    const args = await task();
    seen.length = 0;
    onceAfter(provider === "zoho" ? /^GET .*\/tasks\/me/ : TOKEN, async () => { await stub().removeAccount(sub); await linked(provider); });
    if (provider !== "zoho") await abortAllDurableObjects();
    expect((await call("complete_task", args)).text).toBe("Account was removed");
    expect(changed()).toEqual([]);
  });

  it.each([
    ["is renamed", () => stub().setAlias(sub, "other")],
    ["is given a new permission", () => link("microsoft", universe("microsoft"))],
  ] as [string, () => Promise<unknown>][])("goes on when it %s, with a new refresh token", async (_what, act) => {
    await linked("microsoft");
    const args = await task();
    msFake.rotate = true;
    await abortAllDurableObjects();
    seen.length = 0;
    onceAfter(TOKEN, act);
    expect((await call("complete_task", args)).ok).toBe(true);
    expect(changed()).toHaveLength(1);
  });
});

describe("what does not count as a change", () => {
  it.each([
    ["send_draft", { draft_id: `${ZOHO_FOLDER_IDS.drafts}_7100` }],
    ["update_draft", { draft_id: `${ZOHO_FOLDER_IDS.drafts}_7100`, body: "new" }],
    ["forward_draft", { message_id: `${ZOHO_FOLDER_IDS.inbox}_7001`, to: ["b@example.test"], body: "f" }],
  ])("zoho %s stopped after its attachment was uploaded", async (tool, args) => {
    await linked("zoho");
    const me = emailOf("zoho");
    const attachments = [{ attachmentId: "33", attachmentName: "c.txt", attachmentSize: 1, data: btoa("c") }];
    zohoFake.mailbox(me).messages.push(
      zohoMessage({ id: "7001", thread: "9001", from: "al@example.test", to: me, subject: "S", body: "b", attachments }),
      zohoMessage({ id: "7100", folder: "drafts", from: me, to: "bo@example.test", subject: "D", body: "b", attachments }),
    );
    const upload = /^POST .*messages\/attachments/;
    onceAfter(upload, () => off({ tool }));
    const r = await call(tool, args);
    expect(r.text.startsWith(refusal(tool)), r.text).toBe(true);
    expect(r.text).not.toContain(PARTLY);
    expect(since(upload)).toEqual([]);
  });

  const invalid = () => Response.json({ data: { errorCode: "INVALID_OAUTHTOKEN" }, status: { code: 401 } });
  it("zoho create_label that was turned away with HTTP 200 and an invalid token", async () => {
    await linked("zoho");
    onceAfter(/^POST .*labels$/, () => off({ tool: "create_label" }), invalid);
    const r = await call("create_label", { name: "Lx" });
    expect(r.text.startsWith(refusal("create_label")), r.text).toBe(true);
    expect(r.text).not.toContain(PARTLY);
  });

  it("a read that is turned away so takes nothing off a change before it", async () => {
    await linked("zoho");
    const { task: t } = await ok("create_task", { title: "x" });
    let put = false;
    after = async (req) => {
      if (req.method === "PUT") put = true;
      else if (put) { await off({ tool: "complete_task" }); return invalid(); }
    };
    const r = await call("complete_task", { list_id: t.list_id, task_id: t.id });
    expect(r.text).toMatch(/Zoho accepted the status change/);
  });
});

describe("a 403 from an address without a token", () => {
  it.each([
    ["upload_file", { name: "n.txt", content: "hello" }],
    ["read_file", { file_id: "doc-1" }],
  ])("%s leaves the account's permissions alone", async (tool, args) => {
    await linked("microsoft");
    msFake.drives[emailOf("microsoft")] = [word()];
    const scopes = async () => (await stub().listAccounts())[0].scopes;
    const held = await scopes();
    before = (req) => {
      if (/\/content(\?|$)/.test(req.url)) return new Response(null, { status: 302, headers: { location: "https://download.test/x" } });
      if (/upload\.test|download\.test/.test(req.url)) return Response.json({ error: { code: "accessDenied" } }, { status: 403 });
    };
    const r = await call(tool, args);
    expect(r.ok).toBe(false);
    expect(r.text).not.toContain("needs_scopes");
    expect(await scopes()).toEqual(held);
  });
});

describe("create_task with a linked message", () => {
  // With a token that is about to run out, every request asks for a new one first.
  it.each([["Read", { group: "read" }, 3600], ["get_thread", { tool: "get_thread" }, 3600], ["Read", { group: "read" }, 30]] as const)("does not read the message once %j is off (%o, token for %i s)", async (_what, target, expires_in) => {
    await linked("microsoft");
    msFake.mailboxes[emailOf("microsoft")] = [msMessage({ id: "m1", conv: "c1", from: "al@example.test", to: emailOf("microsoft"), subject: "secret", body: "b" })];
    let tokens = 0;
    after = async (req, res) => {
      if (TOKEN.test(req.url)) {
        if (++tokens === (expires_in === 30 ? 2 : 1)) await off(target);
        return Response.json({ ...await res.json() as object, expires_in });
      }
    };
    const r = await call("create_task", { title: "a", link_message_id: "m1" });
    expect(seen.filter((s) => s.includes("/me/messages/"))).toEqual([]);
    expect(r.ok, r.text).toBe(true);
    expect(r.json).toMatchObject({ task: { link: null }, note: "The link was not added because reading mail is off for this account." });
  });

  it("is stopped as a whole when the tool itself is switched off", async () => {
    await linked("microsoft");
    msFake.mailboxes[emailOf("microsoft")] = [msMessage({ id: "m1", conv: "c1", from: "al@example.test", to: emailOf("microsoft"), subject: "secret", body: "b" })];
    onceAfter(/\/todo\/lists/, () => off({ tool: "create_task" }));
    const r = await call("create_task", { title: "a", link_message_id: "m1" });
    expect(r.text.startsWith(refusal("create_task")), r.text).toBe(true);
    expect(seen.filter((s) => s.startsWith("POST") && !TOKEN.test(s))).toEqual([]);
  });
});

describe("a client whose access ends during its call", () => {
  const mail = async (email: string) => {
    const a = await seed(email);
    fake.mailboxes[email] = [[gmailMessage({ id: "m1", threadId: "t1", messageId: "<m1@example.test>", from: "Al <al@example.test>", to: email, subject: "S", body: "secret body" })]];
    return a;
  };
  const revoke = async (grant: { refresh_token: string; client_id: string }) => {
    const res = await send("/oauth/token", { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ token: grant.refresh_token, client_id: grant.client_id }) });
    expect(res.status).toBe(200);
  };
  const tool = async (token: string, name: string, args: Args) => {
    const { body } = await rpc(token, "tools/call", { name, arguments: args });
    return { isError: !!body.result?.isError, text: body.result?.content?.[0]?.text as string };
  };

  it.each([["search", "a"], ["search", "all"], ["check_new_mail", "a"], ["find_person", undefined]])("%s for %s gives it no more mail", async (name, account) => {
    await mail("a@example.test");
    const grant = await authorize(OWNER, "/mcp");
    const other = await authorize(OWNER, "/mcp");
    const args = name === "find_person" ? { name: "Al" } : name === "search" ? { account, query: "x" } : { account, since_minutes: 60 };
    seen.length = 0;
    onceAfter(TOKEN, () => revoke(grant));
    const r = await tool(grant.access_token, name, args);
    expect(r.text).not.toMatch(/example\.test>|secret/);
    expect(r.text).toMatch(/no longer has access|Access changed/);
    expect(seen.filter((s) => s.includes("gmail.test"))).toEqual([]);

    // Another client of the same owner is not affected, before or during a call.
    after = undefined;
    expect((await tool(other.access_token, "search", { account: "a", query: "x" })).isError).toBe(false);
  });

  it.each(["before the mail is listed", "after the list"])("events/poll gives it no more mail when it ends %s", async (when) => {
    await mail("a@example.test");
    fake.mailboxes["a@example.test"][0][0].internalDate = String(Date.now() + 1000);
    const grant = await authorize(OWNER, "/mcp");
    const poll = async (cursor: string | null) => (await rpc(grant.access_token, "events/poll", { name: "email.received", arguments: {}, cursor })).body;
    const { result } = await poll(null);
    seen.length = 0;
    onceAfter(when.startsWith("before") ? TOKEN : /messages\?/, () => revoke(grant));
    const body = await poll(result.cursor);
    expect(body.error?.message).toMatch(/no longer has access/);
    expect(JSON.stringify(body)).not.toContain("al@example.test");
    expect(seen.filter((s) => /gmail\.test.*messages\/m1/.test(s))).toEqual([]);
  });

  it("another client's end does not stop a call", async () => {
    await mail("a@example.test");
    const grant = await authorize(OWNER, "/mcp");
    const other = await authorize(OWNER, "/mcp");
    onceAfter(TOKEN, () => revoke(other));
    expect(await tool(grant.access_token, "search", { account: "a", query: "x" })).toMatchObject({ isError: false });
  });

  it("asks KV nothing on the way", async () => {
    await mail("a@example.test");
    const reads = await runInDurableObject(stub(), async (instance) => {
      const hub = instance as unknown as { env: { OAUTH_KV: object }; callTool(...args: unknown[]): Promise<{ ok: boolean }> };
      const real = hub.env;
      let n = 0;
      hub.env = { ...real, OAUTH_KV: new Proxy(real.OAUTH_KV, { get: (t, k) => { n++; return Reflect.get(t, k); } }) };
      expect((await hub.callTool("search", { account: "a", query: "x" }, BASE_URL, OWNER, "client-1")).ok).toBe(true);
      hub.env = real;
      return n;
    });
    expect(reads).toBe(0);
  });
});
