import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { exports } from "cloudflare:workers";
import { beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { OWNER, fake, gmailMessage, installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, FOLDER_IDS, msFake, msMessage } from "./fake-microsoft";
import { seed, stub } from "./helpers";
import { MS_CALENDAR_SCOPES } from "../src/calendar-tools";
import { MS_BASE_SCOPES, MS_SCOPES } from "../src/microsoft";
import { MS_CHAT_SCOPES } from "../src/chat-tools";
import { GraphClient } from "../src/graph";
import type { Env } from "../src/env";
import type { TokenCache } from "../src/gmail";
import type { ToolCtx } from "../src/tools";
import { search as searchOutlook } from "../src/outlook-tools";

const ORIGIN = "https://example.com";
const BASE = "https://example.com";
const ALL_MS = [...MS_BASE_SCOPES, MS_SCOPES.settingsWrite];

const send = (path: string, init?: RequestInit) => exports.default.fetch(new Request(`${ORIGIN}${path}`, { redirect: "manual", ...init }));

class Jar {
  private c = new Map<string, string>();
  absorb(res: Response) {
    for (const line of res.headers.getSetCookie()) {
      const [pair, ...attrs] = line.split(";");
      const i = pair.indexOf("=");
      const name = pair.slice(0, i);
      const value = pair.slice(i + 1);
      if (!value || attrs.some((a) => a.trim().toLowerCase() === "max-age=0")) this.c.delete(name);
      else this.c.set(name, value);
    }
  }
  header() {
    return [...this.c].map(([k, v]) => `${k}=${v}`).join("; ");
  }
}

async function go(jar: Jar, path: string, init: RequestInit = {}) {
  const res = await send(path, { ...init, headers: { origin: ORIGIN, ...(init.headers as object), cookie: jar.header() } });
  jar.absorb(res);
  return res;
}

async function uiLogin(email = OWNER) {
  const jar = new Jar();
  fake.codes["code-ui"] = { sub: `g-${email}`, email, scope: "openid email" };
  const start = await go(jar, "/login");
  const target = new URL(start.headers.get("location")!);
  await go(jar, `/login/callback?code=code-ui&state=${encodeURIComponent(target.searchParams.get("state")!)}`);
  return jar;
}

const configure = () => stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);

async function seedMs(email: string, scopes: string[] = ALL_MS) {
  await configure();
  return stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes, provider: "microsoft" });
}

const call = async (name: string, args: Record<string, unknown>) => {
  const r = await stub().callTool(name, args, BASE);
  return { ok: r.ok, text: r.text, json: r.ok ? JSON.parse(r.text) : null };
};

const graphCalls = () => msFake.calls.filter((c) => c.kind === "graph");

const conversation = (email: string) => [
  msMessage({ id: "om1", conv: "conv1", from: "Bob <bob@example.test>", to: email, cc: "Carol <carol@example.test>", subject: "Quarterly numbers", body: "First message", date: "2026-11-20T09:00:00Z", attachments: true }),
  msMessage({ id: "om2", conv: "conv1", from: "Bob <bob@example.test>", to: email, subject: "RE: Quarterly numbers", body: "Second message", date: "2026-11-21T09:00:00Z" }),
  msMessage({ id: "om3", conv: "conv2", from: "spam@example.test", to: email, subject: "Quarterly prize", body: "Junk", folder: "junkemail" }),
];

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  await reset();
  await abortAllDurableObjects();
});

describe("Microsoft app setup on the accounts page", () => {
  it("lets the signed-in owner save an Entra client and stores the secret encrypted", async () => {
    const jar = await uiLogin();
    const before = (await (await go(jar, "/api/state")).json()) as any;
    expect(before.microsoft).toMatchObject({ configured: false, fromEnv: false, redirectUri: `${ORIGIN}/microsoft/callback` });
    expect(before.microsoft.scopes.required).toEqual(expect.arrayContaining(["offline_access", "Mail.ReadWrite", "Mail.Send", "MailboxSettings.Read", "User.Read"]));
    expect(before.microsoft.scopes.optional).toEqual(expect.arrayContaining(["MailboxSettings.ReadWrite", MS_CALENDAR_SCOPES.read, MS_CALENDAR_SCOPES.readWrite, "Files.ReadWrite", "Contacts.ReadWrite", "People.Read", "Tasks.ReadWrite"]));
    expect(before.microsoft.scopes.optional).toEqual(expect.arrayContaining(["MailboxSettings.ReadWrite", MS_CHAT_SCOPES.chat, MS_CHAT_SCOPES.send, MS_CHAT_SCOPES.teams, MS_CHAT_SCOPES.channels, MS_CHAT_SCOPES.messages, MS_CHAT_SCOPES.channelSend]));

    const bad = await go(jar, "/api/microsoft", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ clientId: "nope", clientSecret: MS_CLIENT_SECRET }) });
    expect(bad.status).toBe(400);
    expect(((await bad.json()) as any).error).toBe("bad_client_id");
    const badSecret = await go(jar, "/api/microsoft", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ clientId: MS_CLIENT_ID, clientSecret: "short" }) });
    expect(((await badSecret.json()) as any).error).toBe("bad_client_secret");

    const ok = await go(jar, "/api/microsoft", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ clientId: ` ${MS_CLIENT_ID} `, clientSecret: MS_CLIENT_SECRET }) });
    expect(ok.status).toBe(200);
    const after = (await (await go(jar, "/api/state")).json()) as any;
    expect(after.microsoft).toMatchObject({ configured: true, clientId: MS_CLIENT_ID });
    expect(JSON.stringify(after)).not.toContain(MS_CLIENT_SECRET);

    const raw = await runInDurableObject(stub(), (_i, state) => state.storage.sql.exec("SELECT * FROM provider_config").toArray());
    expect(raw).toHaveLength(1);
    expect(JSON.stringify(raw)).not.toContain(MS_CLIENT_SECRET);
  });

  it("refuses to save the client without an owner session or from another origin", async () => {
    const anon = await send("/api/microsoft", { method: "POST", headers: { "content-type": "application/json", origin: ORIGIN }, body: JSON.stringify({ clientId: MS_CLIENT_ID, clientSecret: MS_CLIENT_SECRET }) });
    expect(anon.status).toBe(401);
    const jar = await uiLogin();
    const cross = await go(jar, "/api/microsoft", { method: "POST", headers: { "content-type": "application/json", origin: "https://evil.test" }, body: JSON.stringify({ clientId: MS_CLIENT_ID, clientSecret: MS_CLIENT_SECRET }) });
    expect(cross.status).toBe(403);
    expect((await stub().microsoftState()).configured).toBe(false);
  });
});

describe("Microsoft account linking", () => {
  async function link(jar: Jar, code: string, grant: { id: string; email: string; scope: string; refresh?: string; mailNull?: boolean }, query = "") {
    msFake.codes[code] = grant;
    const start = await go(jar, `/microsoft/start${query}`);
    expect(start.status).toBe(302);
    const target = new URL(start.headers.get("location")!);
    const cb = await go(jar, `/microsoft/callback?code=${code}&state=${encodeURIComponent(target.searchParams.get("state")!)}`);
    return { target, cb };
  }

  it("sends the owner to the common endpoint with offline access and links the mailbox", async () => {
    const jar = await uiLogin();
    await configure();
    const scope = "openid email offline_access User.Read Mail.ReadWrite Mail.Send MailboxSettings.Read";
    const { target, cb } = await link(jar, "mc1", { id: "aad-1", email: "Pat@Contoso.test", scope, refresh: "msrt-pat@contoso.test" });
    expect(`${target.origin}${target.pathname}`).toBe("https://mslogin.test/common/oauth2/v2.0/authorize");
    expect(target.searchParams.get("client_id")).toBe(MS_CLIENT_ID);
    expect(target.searchParams.get("response_type")).toBe("code");
    expect(target.searchParams.get("response_mode")).toBe("query");
    expect(target.searchParams.get("redirect_uri")).toBe(`${ORIGIN}/microsoft/callback`);
    expect(target.searchParams.get("prompt")).toBe("select_account");
    const asked = target.searchParams.get("scope")!.split(" ");
    expect(asked).toEqual(expect.arrayContaining(["offline_access", "Mail.ReadWrite", "Mail.Send", "MailboxSettings.Read"]));
    expect(asked).not.toContain("MailboxSettings.ReadWrite");
    expect(cb.headers.get("location")).toBe("/?linked=pat");

    const form = msFake.tokenForms.find((f) => f.grant_type === "authorization_code")!;
    expect(form).toMatchObject({ client_id: MS_CLIENT_ID, client_secret: MS_CLIENT_SECRET, code: "mc1", redirect_uri: `${ORIGIN}/microsoft/callback` });
    expect(form.scope.split(" ")).toEqual(asked);

    const [acct] = await stub().listAccounts();
    expect(acct).toMatchObject({ sub: "ms:aad-1", email: "pat@contoso.test", provider: "microsoft", alias: "pat", status: "ok", isDefault: true });
    expect(acct.groups.send).toBe(false);
  });

  it("refuses a guest whose only address is a #EXT# user principal name", async () => {
    const jar = await uiLogin();
    await configure();
    msFake.codes["mc9"] = { id: "guest", email: "g@contoso.test", scope: "Mail.ReadWrite", refresh: "msrt-g@contoso.test" };
    const start = await go(jar, "/microsoft/start");
    const state = new URL(start.headers.get("location")!).searchParams.get("state")!;
    msFake.users["g@contoso.test"] = { id: "guest", mail: null, userPrincipalName: "g_contoso.test#EXT#@tenant.onmicrosoft.test" };
    const origCodes = msFake.codes["mc9"];
    // The token endpoint fills users from the code; make it keep the guest UPN.
    msFake.codes["mc9"] = { ...origCodes, mailNull: true, email: "g_contoso.test#EXT#@tenant.onmicrosoft.test" };
    const cb = await go(jar, `/microsoft/callback?code=mc9&state=${encodeURIComponent(state)}`);
    expect(cb.headers.get("location")).toBe("/?link_error=no_identity");
    expect(await stub().listAccounts()).toHaveLength(0);
  });

  it("asks for MailboxSettings.ReadWrite only when the settings box is ticked, and uses the UPN when mail is empty", async () => {
    const jar = await uiLogin();
    await configure();
    const { target } = await link(jar, "mc2", { id: "msa-2", email: "someone@outlook.test", scope: "Mail.ReadWrite", refresh: "msrt-someone@outlook.test", mailNull: true }, "?settings=1");
    expect(target.searchParams.get("scope")).toContain("MailboxSettings.ReadWrite");
    const [acct] = await stub().listAccounts();
    expect(acct.email).toBe("someone@outlook.test");
    expect(acct.status).toBe("needs_scopes");
  });

  it("sends the owner back with an error when no Microsoft app is set up", async () => {
    const jar = await uiLogin();
    const start = await go(jar, "/microsoft/start");
    expect(start.headers.get("location")).toBe("/?link_error=microsoft_not_set_up");
  });

  it("refuses a callback whose state does not match, and a start without a session", async () => {
    const jar = await uiLogin();
    await configure();
    msFake.codes["mc3"] = { id: "x", email: "x@contoso.test", scope: "Mail.ReadWrite", refresh: "msrt-x" };
    await go(jar, "/microsoft/start");
    const cb = await go(jar, "/microsoft/callback?code=mc3&state=forged");
    expect(cb.headers.get("location")).toBe("/?link_error=expired");
    expect(await stub().listAccounts()).toHaveLength(0);
    expect((await send("/microsoft/start")).headers.get("location")).toBe("/");
  });

  it("reports the Entra error code, not its description, when the code exchange fails", async () => {
    const jar = await uiLogin();
    await configure();
    const start = await go(jar, "/microsoft/start");
    const state = new URL(start.headers.get("location")!).searchParams.get("state")!;
    const cb = await go(jar, `/microsoft/callback?code=unknown&state=${encodeURIComponent(state)}`);
    expect(cb.headers.get("location")).toBe("/?link_error=invalid_grant");
  });

  it("asks for a service's scopes from services=, and ignores unknown ids", async () => {
    const jar = await uiLogin();
    await configure();
    const scopesFor = async (query: string) => new URL((await go(jar, `/microsoft/start${query}`)).headers.get("location")!).searchParams.get("scope")!.split(" ");
    const plain = await scopesFor("");
    expect(plain).not.toContain(MS_SCOPES.settingsWrite);
    expect(await scopesFor("?services=settings")).toEqual([...plain, MS_SCOPES.settingsWrite]);
    expect(await scopesFor("?services=nope,settings")).toEqual([...plain, MS_SCOPES.settingsWrite]);
    expect(await scopesFor("?services=nope,constructor")).toEqual(plain);
  });

  it("adds both Microsoft Contacts grants and preserves the existing account grants", async () => {
    const jar = await uiLogin();
    const held = [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.read];
    const acct = await seedMs("pat@contoso.test", held);
    const expected = [...held, MS_SCOPES.contactsWrite, MS_SCOPES.people];
    const grant = { id: "id-pat@contoso.test", email: acct.email, scope: expected.join(" "), refresh: "msrt-pat2" };
    const { target, cb } = await link(jar, "contacts", grant, `?account=${encodeURIComponent(acct.sub)}&services=contacts`);
    expect(target.searchParams.get("scope")!.split(" ")).toEqual(expect.arrayContaining(expected));
    expect(cb.headers.get("location")).toBe("/?linked=pat");
    expect((await stub().listAccounts())[0]).toMatchObject({ scopes: expect.arrayContaining(expected), services: { contacts: true } });
  });

  it("with account= asks for every scope the account holds plus the service, and keeps its alias and switches", async () => {
    const jar = await uiLogin();
    const held = ["openid", "email", "offline_access", "profile", ...MS_BASE_SCOPES];
    const acct = await seedMs("pat@contoso.test", held);
    expect(acct.services.settings).toBe(false);
    expect(acct.services.calendar).toBe(false);
    expect(acct.services.files).toBe(false);
    expect(acct.services.contacts).toBe(false);
    expect(acct.services.tasks).toBe(false);
    await stub().setAlias(acct.sub, "office");
    await stub().setSwitch(acct.sub, { group: "send" }, true);
    const grant = { id: "id-pat@contoso.test", email: "pat@contoso.test", scope: [...held, MS_SCOPES.settingsWrite].join(" "), refresh: "msrt-pat2" };
    const { target, cb } = await link(jar, "mc10", grant, `?account=${encodeURIComponent(acct.sub)}&services=settings`);
    const asked = target.searchParams.get("scope")!.split(" ");
    expect(asked).toEqual(expect.arrayContaining([...held, MS_SCOPES.settingsWrite]));
    expect(new Set(asked.map((s) => s.toLowerCase())).size).toBe(asked.length);
    expect(target.searchParams.get("login_hint")).toBe("pat@contoso.test");
    expect(cb.headers.get("location")).toBe("/?linked=office");
    const [after] = await stub().listAccounts();
    expect(after).toMatchObject({ sub: acct.sub, alias: "office", status: "ok", services: { settings: true } });
    expect(after.groups.send).toBe(true);
  });

  it("refuses a callback for a different mailbox than account= named, and stores nothing", async () => {
    const jar = await uiLogin();
    const acct = await seedMs("pat@contoso.test", MS_BASE_SCOPES);
    const { cb } = await link(jar, "mc11", { id: "someone-else", email: "eve@contoso.test", scope: ALL_MS.join(" "), refresh: "msrt-eve" }, `?account=${encodeURIComponent(acct.sub)}&services=settings`);
    expect(cb.headers.get("location")).toBe("/?link_error=wrong_account");
    const accounts = await stub().listAccounts();
    expect(accounts).toHaveLength(1);
    expect(accounts[0]).toMatchObject({ sub: acct.sub, scopes: MS_BASE_SCOPES, services: { settings: false } });
  });

  it("shows granted services on Microsoft accounts, from scopes stored before services existed", async () => {
    await seedMs("a@contoso.test", MS_BASE_SCOPES);
    await seedMs("b@contoso.test", ALL_MS);
    const services = Object.fromEntries((await stub().listAccounts()).map((a) => [a.email, a.services]));
    expect(services["a@contoso.test"].settings).toBe(false);
    expect(services["b@contoso.test"].settings).toBe(true);
    expect(services["a@contoso.test"].calendar).toBe(false);
    expect(services["b@contoso.test"].calendar).toBe(false);
    expect(services["a@contoso.test"].files).toBe(false);
    expect(services["b@contoso.test"].files).toBe(false);
    expect(services["a@contoso.test"].contacts).toBe(false);
    expect(services["b@contoso.test"].contacts).toBe(false);
    expect(services["a@contoso.test"].tasks).toBe(false);
    expect(services["b@contoso.test"].tasks).toBe(false);
  });
});

describe("mail tools on a Microsoft account", () => {
  it("searches, groups messages into conversations newest first, hides junk, and tags the account", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const r = await call("search", { account: "pat", query: "quarterly" });
    expect(r.ok).toBe(true);
    expect(r.json.account).toBe("pat");
    expect(r.json.threads).toHaveLength(1);
    expect(r.json.threads[0]).toMatchObject({ thread_id: "conv1", from: "Bob <bob@example.test>", messages: 2, labels: expect.arrayContaining(["INBOX", "UNREAD"]) });
    const list = graphCalls().find((c) => c.path === "messages")!;
    expect(list.query.$search).toBe('"quarterly"');
    expect(msFake.calls.filter((c) => c.kind === "batch")).toHaveLength(1);

    const withJunk = await call("search", { account: "pat", query: "quarterly", include_spam_trash: true });
    expect(withJunk.json.threads.map((t: any) => t.thread_id)).toEqual(["conv2", "conv1"]);
    // Folder ids are looked up once per account.
    expect(msFake.calls.filter((c) => c.kind === "batch")).toHaveLength(1);
  });

  it("turns the inbox quick command's Gmail operators into an Outlook filter", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const r = await call("search", { account: "pat", query: "is:unread in:inbox newer_than:2d" });
    expect(r.ok).toBe(true);
    const q = graphCalls().find((c) => c.path === "mailFolders/inbox/messages")!;
    expect(q.query.$search).toBeUndefined();
    expect(q.query.$filter).toMatch(/^receivedDateTime ge \d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ and isRead eq false$/);
    expect(q.query.$orderby).toBe("receivedDateTime desc");
  });

  it("searches Gmail and Microsoft accounts together with account all", async () => {
    await seed("g@example.test");
    fake.mailboxes["g@example.test"] = [[gmailMessage({ id: "gm1", threadId: "gt1", from: "Ann <ann@example.test>", to: "g@example.test", subject: "Quarterly", body: "gmail body", messageId: "<gm1@example.test>" })]];
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const r = await call("search", { account: "all", query: "quarterly" });
    expect(r.ok).toBe(true);
    expect(r.json.errors).toEqual([]);
    const byAccount = Object.fromEntries(r.json.results.map((x: any) => [x.account, x.threads.map((t: any) => t.thread_id)]));
    expect(byAccount).toEqual({ g: ["gt1"], pat: ["conv1"] });
    const accounts = (await call("list_accounts", {})).json.accounts;
    expect(accounts.map((a: any) => [a.alias, a.provider])).toEqual([["g", "google"], ["pat", "microsoft"]]);
  });

  it("reads a conversation with bodies in the untrusted block and lists file attachments", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const r = await call("get_thread", { account: "pat", thread_id: "conv1" });
    expect(r.ok).toBe(true);
    expect(r.json.messages.map((m: any) => m.message_id)).toEqual(["om1", "om2"]);
    expect(r.json.messages[0].body).toContain("<<<UNTRUSTED_EMAIL_CONTENT account=pat id=om1");
    expect(r.json.messages[0].attachments).toEqual([{ attachment_id: "msatt1", filename: "invoice.pdf", mime_type: "application/pdf", size: 1200 }]);
    expect(r.json.messages[0].cc).toBe("Carol <carol@example.test>");
    const list = graphCalls().find((c) => c.path === "messages")!;
    expect(list.query.$filter).toBe("conversationId eq 'conv1'");

    const att = await call("get_attachment", { account: "pat", message_id: "om1", attachment_id: "msatt1", as_text: true });
    expect(att.json.text).toContain("hello attachment");
    expect((await call("get_thread", { account: "pat", thread_id: "conv-missing" })).text).toMatch(/Thread not found/);
  });

  it("archives, marks read, stars and trashes every message of the conversation", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const box = msFake.mailboxes["pat@contoso.test"];
    expect((await call("mark_read", { account: "pat", thread_id: "conv1" })).ok).toBe(true);
    expect(box.filter((m) => m.conversationId === "conv1").every((m) => m.isRead)).toBe(true);
    expect((await call("star", { account: "pat", thread_id: "conv1" })).ok).toBe(true);
    expect(box.find((m) => m.id === "om2")!.flag.flagStatus).toBe("flagged");
    expect(box.find((m) => m.id === "om1")!.flag.flagStatus).toBe("notFlagged");
    expect((await call("archive", { account: "pat", thread_id: "conv1" })).json).toMatchObject({ account: "pat", removed: ["INBOX"] });
    expect(box.filter((m) => m.conversationId === "conv1").map((m) => m.parentFolderId)).toEqual([FOLDER_IDS.archive, FOLDER_IDS.archive]);
    expect((await call("trash", { account: "pat", thread_id: "conv1" })).ok).toBe(true);
    expect(box.filter((m) => m.conversationId === "conv1").every((m) => m.parentFolderId === FOLDER_IDS.deleteditems)).toBe(true);
    expect((await call("untrash", { account: "pat", thread_id: "conv1" })).ok).toBe(true);
    expect(box.filter((m) => m.conversationId === "conv1").every((m) => m.parentFolderId === FOLDER_IDS.inbox)).toBe(true);
  });

  it("leaves the whole thread in Deleted Items when Outlook omits draft status", async () => {
    const email = "pat@contoso.test";
    await seedMs(email);
    const box = conversation(email);
    msFake.mailboxes[email] = box;
    const thread = { account: "pat", thread_id: "conv1" };
    expect((await call("trash", thread)).ok).toBe(true);
    const folders = box.map(m => m.parentFolderId);
    Reflect.deleteProperty(box[1], "isDraft");
    expect((await call("untrash", thread)).text).toContain("Nothing was restored");
    expect(box.map(m => m.parentFolderId)).toEqual(folders);
  });

  it("restores an Outlook draft to Drafts and received mail to Inbox in the same thread", async () => {
    const email = "pat@contoso.test";
    await seedMs(email);
    const box = conversation(email);
    box.push(msMessage({ id: "reply", conv: "conv1", from: email, to: "bob@example.test", subject: "RE: Quarterly numbers", body: "Unsent", folder: "drafts", isDraft: true }));
    msFake.mailboxes[email] = box;
    const thread = { account: "pat", thread_id: "conv1" };
    expect((await call("trash", thread)).ok).toBe(true);
    expect(box.at(-1)?.parentFolderId).toBe(FOLDER_IDS.deleteditems);
    expect((await call("untrash", thread)).json).toMatchObject({ trashed: false });
    expect(graphCalls().find((c) => c.path === "mailFolders/deleteditems/messages")?.query.$select.split(",")).toContain("isDraft");
    expect(box.map((m) => m.parentFolderId)).toEqual([FOLDER_IDS.inbox, FOLDER_IDS.inbox, FOLDER_IDS.junkemail, FOLDER_IDS.drafts]);
  });

  it("maps labels to Outlook categories and refuses unknown ones", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const labels = await call("list_labels", { account: "pat" });
    expect(labels.json.labels.map((l: any) => l.name)).toEqual(["INBOX", "UNREAD", "STARRED", "Clients"]);
    const unknown = await call("modify_labels", { account: "pat", thread_id: "conv1", add: ["Nope"] });
    expect(unknown.text).toMatch(/Unknown label: Nope/);
    const ok = await call("modify_labels", { account: "pat", thread_id: "conv1", add: ["clients", "STARRED"], remove: ["UNREAD"] });
    expect(ok.json).toMatchObject({ added: ["STARRED", "Clients"], removed: ["UNREAD"] });
    const m1 = msFake.mailboxes["pat@contoso.test"].find((m) => m.id === "om1")!;
    expect(m1).toMatchObject({ categories: ["Clients"], isRead: true, flag: { flagStatus: "flagged" } });
  });

  it("creates, replies to and forwards drafts as Graph drafts, never sending", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const d = await call("create_draft", { account: "pat", to: ["Ann <ann@example.test>"], subject: "Hi", body: "Hello there" });
    expect(d.ok).toBe(true);
    const post = graphCalls().find((c) => c.method === "POST" && c.path === "messages")!;
    expect(post.body).toEqual({ subject: "Hi", body: { contentType: "text", content: "Hello there" }, toRecipients: [{ emailAddress: { address: "ann@example.test", name: "Ann" } }] });
    expect((await call("create_draft", { account: "pat", to: ["x@example.test"], subject: "a\r\nBcc: evil@example.test", body: "b" })).text).toMatch(/control character/);

    const reply = await call("reply_draft", { account: "pat", thread_id: "conv1", body: "Thanks", reply_all: true });
    expect(reply.ok).toBe(true);
    expect(graphCalls().some((c) => c.path === "messages/om2/createReplyAll" && c.body.comment === "Thanks")).toBe(true);
    expect(reply.json).toMatchObject({ thread_id: "conv1", to: ["bob@example.test"] });

    const fwd = await call("forward_draft", { account: "pat", message_id: "om1", to: ["dan@example.test"], body: "FYI" });
    expect(fwd.ok).toBe(true);
    expect(graphCalls().find((c) => c.path === "messages/om1/createForward")!.body).toEqual({ toRecipients: [{ emailAddress: { address: "dan@example.test" } }], comment: "FYI" });
    expect(graphCalls().some((c) => c.path.endsWith("/send"))).toBe(false);
  });

  it("sends html_body to Graph as an HTML body, keeping the quoted original on replies", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const d = (await call("create_draft", { account: "pat", to: ["ann@example.test"], subject: "Hi", body: "Plain", html_body: "<p>Rich</p>" })).json;
    expect(graphCalls().find((c) => c.method === "POST" && c.path === "messages")!.body.body).toEqual({ contentType: "html", content: "<p>Rich</p>" });
    expect((await call("update_draft", { account: "pat", draft_id: d.draft_id, body: "Plain", html_body: "<p>New</p>" })).ok).toBe(true);
    expect(graphCalls().find((c) => c.method === "PATCH" && c.path === `messages/${d.draft_id}`)!.body.body).toEqual({ contentType: "html", content: "<p>New</p>" });

    const r = await call("reply_draft", { account: "pat", thread_id: "conv1", body: "Plain", html_body: "<p>Thanks</p>" });
    expect(r.ok).toBe(true);
    expect(graphCalls().find((c) => c.path.endsWith("/createReply"))!.body).toEqual({});
    const patch = graphCalls().find((c) => c.method === "PATCH" && c.path === `messages/${r.json.draft_id}`)!;
    expect(patch.body.body.contentType).toBe("html");
    expect(patch.body.body.content).toMatch(/^<html><body><p>Thanks<\/p><div id="quote">/);
    expect(graphCalls().some((c) => c.path.endsWith("/send"))).toBe(false);
  });

  it("keeps Send off by default and only sends, updates or deletes real drafts", async () => {
    const acct = await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    const d = (await call("create_draft", { account: "pat", to: ["ann@example.test"], subject: "Hi", body: "x" })).json;
    const off = await call("send_draft", { account: "pat", draft_id: d.draft_id });
    expect(off.text).toMatch(/switched off/);
    await stub().setSwitch(acct.sub, { group: "send" }, true);
    expect((await call("send_draft", { account: "pat", draft_id: "om1" })).text).toMatch(/Draft not found/);
    expect((await call("delete_draft", { account: "pat", draft_id: "om1" })).text).toMatch(/Draft not found/);
    expect((await call("update_draft", { account: "pat", draft_id: "om1", body: "x" })).text).toMatch(/Draft not found/);
    expect(msFake.mailboxes["pat@contoso.test"].some((m) => m.id === "om1")).toBe(true);
    const sent = await call("send_draft", { account: "pat", draft_id: d.draft_id });
    expect(sent.json).toMatchObject({ account: "pat", sent: true });
    expect(graphCalls().filter((c) => c.path === `messages/${d.draft_id}/send`)).toHaveLength(1);
  });

  it("percent-encodes Outlook ids that hold slashes and plus signs", async () => {
    await seedMs("pat@contoso.test");
    await call("delete_draft", { account: "pat", draft_id: "AAMk/x+y=" });
    expect(graphCalls().at(-1)?.path).toBe("messages/AAMk%2Fx%2By%3D");
    expect((await call("get_thread", { account: "pat", thread_id: "c'1" })).text).toMatch(/Invalid arguments/);
  });

  it("refuses Send without Mail.Send and the Settings tools without MailboxSettings.ReadWrite", async () => {
    const acct = await seedMs("pat@contoso.test", [MS_SCOPES.user, MS_SCOPES.readWrite, MS_SCOPES.settingsRead]);
    expect(acct.status).toBe("needs_scopes");
    await stub().setSwitch(acct.sub, { group: "send" }, true);
    await stub().setSwitch(acct.sub, { group: "settings" }, true);
    expect((await call("send_draft", { account: "pat", draft_id: "d1" })).text).toMatch(/Microsoft has not granted Mail.Send/);
    expect((await call("create_filter", { account: "pat", from: "a@example.test", archive: true })).text).toMatch(/MailboxSettings.ReadWrite/);
    expect((await call("list_filters", { account: "pat" })).ok).toBe(true);
    expect((await call("list_send_as", { account: "pat" })).text).toMatch(/not available for Microsoft accounts/);
    expect(graphCalls().some((c) => c.path.endsWith("/send"))).toBe(false);
  });

  it("creates an inbox rule as the Microsoft form of a filter", async () => {
    const acct = await seedMs("pat@contoso.test");
    await stub().setSwitch(acct.sub, { group: "settings" }, true);
    const r = await call("create_filter", { account: "pat", from: "news@example.test", add_label: "clients", archive: true, mark_read: true });
    expect(r.json).toMatchObject({ account: "pat", filter_id: "rule-1" });
    const post = graphCalls().find((c) => c.path === "mailFolders/inbox/messageRules" && c.method === "POST")!;
    expect(post.body).toMatchObject({
      sequence: 1,
      isEnabled: true,
      conditions: { fromAddresses: [{ emailAddress: { address: "news@example.test" } }] },
      actions: { assignCategories: ["Clients"], moveToFolder: FOLDER_IDS.archive, markAsRead: true },
    });
  });

  it.each(["INBOX", "starred", "UNREAD"])("create_filter refuses add_label %s, which an inbox rule cannot set", async (add_label) => {
    const acct = await seedMs("pat@contoso.test");
    await stub().setSwitch(acct.sub, { group: "settings" }, true);
    for (const extra of [{}, { archive: true }]) {
      const r = await call("create_filter", { account: "pat", from: "news@example.test", add_label, ...extra });
      expect(r.ok).toBe(false);
      expect(r.text).toMatch(/cannot be set by an inbox rule/);
    }
    expect(graphCalls().some((c) => c.path === "mailFolders/inbox/messageRules" && c.method === "POST")).toBe(false);
  });
});

describe("review follow-ups", () => {
  it("propagates Graph successful body read failures and accepts empty action responses", async () => {
    const prior = globalThis.fetch;
    const tokens = { get: async () => ({ token: "fake", gen: 1, scope: "" }) } as unknown as TokenCache;
    const client = new GraphClient({ GRAPH_API_BASE: "https://graph.test" } as Env, tokens, {}, false);
    try {
      globalThis.fetch = vi.fn(async () => new Response(new ReadableStream({ start(controller) { controller.error(new Error("broken body")); } }))) as typeof fetch;
      await expect(client.request("GET", "messages")).rejects.toThrow("broken body");
      globalThis.fetch = vi.fn(async () => new Response(null, { status: 202 })) as typeof fetch;
      expect(await client.request("POST", "messages", { maxJsonBytes: 1000 })).toEqual({});
      globalThis.fetch = vi.fn(async () => new Response(null, { status: 204 })) as typeof fetch;
      expect(await client.request("DELETE", "messages/m1")).toEqual({});
    } finally { globalThis.fetch = prior; }
  });

  it("never retries Graph throttling when the client is budgeted", async () => {
    const prior = globalThis.fetch;
    const fakeFetch = vi.fn(async () => new Response(JSON.stringify({ error: { message: "throttled" } }), { status: 429, headers: { "content-type": "application/json", "retry-after": "0" } }));
    const tokens = { get: async () => ({ token: "fake", gen: 1, scope: "" }) } as unknown as TokenCache;
    try {
      globalThis.fetch = fakeFetch as typeof fetch;
      const client = new GraphClient({ GRAPH_API_BASE: "https://graph.test" } as Env, tokens, {}, false);
      await expect(client.request("GET", "messages", { retryOnThrottle: true })).rejects.toMatchObject({ status: 429 });
      expect(fakeFetch).toHaveBeenCalledTimes(1);
    } finally { globalThis.fetch = prior; }
  });

  it("checks the full Outlook folder-search budget before any call", async () => {
    const requests: string[] = [];
    const graph = {
      request: async (_method: string, path: string) => { requests.push(path); return { value: [] }; },
      folders: async () => { requests.push("folders"); return {}; },
    };
    const ctx = { alias: "pat", graph, callBudget: 3 } as unknown as ToolCtx;
    await expect(searchOutlook(ctx, { query: "quarterly", max_results: 1, include_spam_trash: true })).rejects.toThrow(/request budget/);
    expect(requests).toEqual([]);
    ctx.callBudget = 4;
    const result = await searchOutlook(ctx, { query: "quarterly", max_results: 1, include_spam_trash: true });
    expect(result.threads).toEqual([]);
    expect(requests).toHaveLength(4);
  });

  it("keeps ten cold Microsoft searches and a 429 within the fan-out budget", async () => {
    for (let i = 0; i < 10; i++) await seedMs(`m${i}@contoso.test`);
    await abortAllDurableObjects();
    msFake.calls = [];
    msFake.throttleOnce.add("messages");
    const result = await call("search", { account: "all", query: "quarterly" });
    expect(result.ok).toBe(true);
    expect(result.json.errors).toHaveLength(1);
    expect(result.json.results).toHaveLength(9);
    expect(msFake.calls.filter((c) => c.kind === "graph" && c.path === "messages")).toHaveLength(10);
    expect(msFake.calls.length).toBeLessThanOrEqual(36);
  });

  it("searches as many full Outlook mailboxes as fit and names the skipped accounts", async () => {
    for (let i = 0; i < 10; i++) await seedMs(`m${i}@contoso.test`);
    await abortAllDurableObjects();
    msFake.calls = [];
    const result = await call("search", { account: "all", query: "quarterly", include_spam_trash: true });
    expect(result.ok).toBe(true);
    expect(result.json.results).toHaveLength(7);
    expect(result.json.errors).toHaveLength(3);
    expect(result.json.errors.every((entry: any) => entry.account && /request budget/.test(entry.error))).toBe(true);
    expect(msFake.calls.filter((c) => c.kind === "graph")).toHaveLength(21);
    expect(msFake.calls.filter((c) => c.kind === "batch")).toHaveLength(7);
    expect(msFake.calls.length).toBeLessThanOrEqual(36);
  });
  it("asks for immutable ids on every Graph call and retries once when throttled", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    msFake.throttleOnce.add("messages");
    const r = await call("search", { account: "pat", query: "quarterly" });
    expect(r.ok).toBe(true);
    expect(graphCalls().filter((c) => c.path === "messages")).toHaveLength(2);
    expect(graphCalls().every((c) => c.prefer?.includes('IdType="ImmutableId"'))).toBe(true);
    await call("get_thread", { account: "pat", thread_id: "conv1" });
    expect(graphCalls().find((c) => c.query.$filter === "conversationId eq 'conv1'")!.prefer).toBe('IdType="ImmutableId", outlook.body-content-type="text"');
  });

  it("checks an attachment's size before downloading it", async () => {
    await seedMs("pat@contoso.test");
    msFake.attachmentSize = 5_000_000;
    const r = await call("get_attachment", { account: "pat", message_id: "om1", attachment_id: "big" });
    expect(r.text).toMatch(/over the 1000000 byte limit/);
    expect(graphCalls().filter((c) => c.path === "messages/om1/attachments/big").map((c) => c.query.$select)).toEqual(["id,size"]);
  });

  it("answers the recipients of the owner's own latest message, not the owner", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = [
      ...conversation("pat@contoso.test"),
      msMessage({ id: "om4", conv: "conv1", from: "Pat <pat@contoso.test>", to: "bob@example.test", subject: "RE: Quarterly numbers", body: "My answer", folder: "sentitems", date: "2026-11-22T09:00:00Z" }),
    ];
    const r = await call("reply_draft", { account: "pat", thread_id: "conv1", body: "Following up" });
    expect(r.json.to).toEqual(["bob@example.test"]);
    expect(graphCalls().some((c) => c.path === "messages/om4/createReply")).toBe(true);
  });

  it("says a reply to a note to self goes to the owner, rather than to nobody", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = [msMessage({ id: "n1", conv: "note", from: "Pat <pat@contoso.test>", to: "pat@contoso.test", subject: "Note", body: "To self", folder: "inbox" })];
    const r = await call("reply_draft", { account: "pat", thread_id: "note", body: "Done" });
    expect(r.json.to).toEqual(["pat@contoso.test"]);
  });

  it("refuses conversations longer than it can change in one go", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = Array.from({ length: 101 }, (_, i) => msMessage({ id: `l${i}`, conv: "long", from: "a@example.test", to: "pat@contoso.test", subject: "s", body: "b" }));
    expect((await call("archive", { account: "pat", thread_id: "long" })).text).toMatch(/more than 100 messages/);
    expect(graphCalls().some((c) => c.path.endsWith("/move"))).toBe(false);
  });

  it("finds trashed mail when asked, in date order with the rest, though a mailbox-wide Outlook search skips Deleted Items", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = [
      ...conversation("pat@contoso.test"),
      msMessage({ id: "om4", conv: "conv4", from: "bob@example.test", to: "pat@contoso.test", subject: "Quarterly old", body: "Binned", folder: "deleteditems", date: "2026-11-20T12:00:00Z" }),
    ];
    expect((await call("search", { account: "pat", query: "quarterly" })).json.threads.map((t: any) => t.thread_id)).toEqual(["conv1"]);
    const all = await call("search", { account: "pat", query: "quarterly", include_spam_trash: true });
    expect(all.json.threads.map((t: any) => t.thread_id)).toEqual(["conv2", "conv1", "conv4"]);
  });

  it("refuses to star a conversation that holds only a draft instead of claiming it did", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = [msMessage({ id: "d1", conv: "convd", from: "pat@contoso.test", to: "bob@example.test", subject: "Draft", body: "x", folder: "drafts", isDraft: true })];
    const r = await call("star", { account: "pat", thread_id: "convd", starred: true });
    expect(r.ok).toBe(false);
    expect(r.text).toMatch(/cannot star a draft/);
    expect(graphCalls().some((c) => c.method === "PATCH")).toBe(false);
  });

  it("lists accounts with the link to the page where they are managed", async () => {
    await seedMs("pat@contoso.test");
    const r = await call("list_accounts", {});
    expect(r.json.manage_url).toBe(`${BASE}/`);
    expect(r.json.accounts[0]).toMatchObject({ alias: "pat", provider: "microsoft" });
  });

  it("reports an account without a mailbox on Check instead of calling it working", async () => {
    const acct = await seedMs("nobox@contoso.test");
    msFake.noMailbox.add("nobox@contoso.test");
    expect(await stub().checkAccount(acct.sub)).toMatchObject({ error: "This Microsoft account has no mailbox" });
  });

  it("serves an account's photo, falling back to the unsized one, and keeps it", async () => {
    const sized = await seedMs("pat@contoso.test");
    const plain = await seedMs("sam@outlook.test");
    const none = await seedMs("kim@contoso.test");
    msFake.photos["pat@contoso.test"] = "sized";
    msFake.photos["sam@outlook.test"] = "plain";
    const a = await stub().accountPhoto(sized.sub);
    expect(a?.type).toBe("image/jpeg");
    expect(new Uint8Array(a!.bytes)[4]).toBe("photos/96x96/$value".length);
    const b = await stub().accountPhoto(plain.sub);
    expect(new Uint8Array(b!.bytes)[4]).toBe("photo/$value".length);
    expect(await stub().accountPhoto(none.sub)).toBeNull();
    const before = msFake.calls.length;
    await stub().accountPhoto(sized.sub);
    await stub().accountPhoto(none.sub);
    expect(msFake.calls.length).toBe(before);
  });

  it("refuses out-of-range dates instead of sending them to Outlook", async () => {
    await seedMs("pat@contoso.test");
    expect((await call("search", { account: "pat", query: "after:2026/13/45" })).text).toMatch(/Not a date this search understands: after:2026\/13\/45/);
    expect((await call("search", { account: "pat", query: "newer_than:99999d" })).text).toMatch(/Not a date/);
    expect(graphCalls().some((c) => c.path === "messages")).toBe(false);
  });

  it("does not repeat a POST that answered 503, but does repeat a throttled one", async () => {
    await seedMs("pat@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = conversation("pat@contoso.test");
    msFake.throttleOnce.add("messages/om2/createReply");
    expect((await call("reply_draft", { account: "pat", thread_id: "conv1", body: "x" })).ok).toBe(true);
    expect(graphCalls().filter((c) => c.path === "messages/om2/createReply")).toHaveLength(2);
    msFake.unavailableOnce.add("messages");
    expect((await call("create_draft", { account: "pat", to: ["a@example.test"], subject: "s", body: "b" })).text).toMatch(/503/);
    expect(graphCalls().filter((c) => c.method === "POST" && c.path === "messages")).toHaveLength(1);
  });
});

describe("Microsoft tokens", () => {
  it("stores the rotated refresh token and uses it next time", async () => {
    await seedMs("pat@contoso.test");
    msFake.rotate = true;
    expect((await call("list_labels", { account: "pat" })).ok).toBe(true);
    const first = msFake.tokenForms.filter((f) => f.grant_type === "refresh_token");
    expect(first.map((f) => f.refresh_token)).toEqual(["msrt-pat@contoso.test"]);
    expect(first[0].scope.split(" ")).toEqual(expect.arrayContaining(["offline_access", "Mail.ReadWrite"]));
    const raw = await runInDurableObject(stub(), (_i, state) => state.storage.sql.exec<{ refresh_token: string }>("SELECT refresh_token FROM accounts").one().refresh_token);
    expect(raw).not.toContain("msrt-");
    await abortAllDurableObjects();
    expect((await call("list_labels", { account: "pat" })).ok).toBe(true);
    expect(msFake.tokenForms.filter((f) => f.grant_type === "refresh_token").map((f) => f.refresh_token)).toEqual(["msrt-pat@contoso.test", "msrt-pat@contoso.test~1"]);
  });

  it("marks the account reauth_needed when Entra refuses the refresh token", async () => {
    await seedMs("pat@contoso.test");
    msFake.invalidGrant.add("msrt-pat@contoso.test");
    const r = await call("list_labels", { account: "pat" });
    expect(r.text).toMatch(/reauth_needed/);
    expect((await stub().listAccounts())[0].status).toBe("reauth_needed");
  });

  it("checks a Microsoft account against its inbox and removes it without a revoke call", async () => {
    const acct = await seedMs("pat@contoso.test");
    expect(await stub().checkAccount(acct.sub)).toEqual({ status: "ok" });
    expect(graphCalls().some((c) => c.path === "mailFolders/inbox" && c.query.$select === "id")).toBe(true);
    expect(await stub().removeAccount(acct.sub)).toEqual({ revoked: false });
    expect(fake.revoked).toEqual([]);
    expect(await stub().listAccounts()).toHaveLength(0);
  });
});
