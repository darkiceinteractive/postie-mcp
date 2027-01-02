import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { env, exports } from "cloudflare:workers";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { OWNER, fake, gmailMessage, installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_FOLDER_IDS, zohoFake, zohoMessage } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { encryptToken } from "../src/crypto";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { FILE_SCOPES } from "../src/files-tools";
import { ZOHO_BASE_SCOPES, ZOHO_SCOPES, ZOHO_DCS, zohoAccountsBase, zohoMailBase } from "../src/zoho";
import { getThread, recentMail } from "../src/zoho-tools";
import type { ToolCtx } from "../src/tools";

const ORIGIN = "https://example.com";
const BASE = "https://example.com";
const REDIRECT = `${ORIGIN}/zoho/callback`;
const ALL_ZOHO = ZOHO_BASE_SCOPES.join(" ");
const optionalReads = ["ZohoCalendar.calendar.READ", "ZohoCalendar.event.READ", "zohocontacts.contactapi.READ", "ZohoMail.tasks.READ"];
const workDriveReads = ["WorkDrive.files.READ", "WorkDrive.users.READ", "WorkDrive.team.READ"];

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

const configure = () => stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);

let zuid = 8800000;
// Links a Zoho mailbox through the Hub, as the callback does, in the au data centre.
async function seedZoho(email: string, scope = ALL_ZOHO, dc = "au") {
  await configure();
  const code = `zc-${email}`;
  zohoFake.codes[code] = { zuid: ++zuid, email, scope };
  const r = await stub().linkZoho(code, REDIRECT, ZOHO_BASE_SCOPES, dc);
  if ("error" in r) throw new Error(r.error);
  return r.account;
}

const call = async (name: string, args: Record<string, unknown>) => {
  const r = await stub().callTool(name, args, BASE);
  return { ok: r.ok, text: r.text, json: r.ok ? JSON.parse(r.text) : null };
};

const mints = () => zohoFake.calls.filter((c) => c.kind === "token");
const sql = <T = Record<string, unknown>>(q: string, ...args: unknown[]) => runInDurableObject(stub(), (_i, state) => state.storage.sql.exec(q, ...args).toArray() as T[]);

const conversation = (email: string) => [
  zohoMessage({ id: "201", thread: "7001", from: "Bob <bob@example.test>", to: email, cc: "Carol <carol@example.test>", subject: "Quarterly numbers", body: "First message", date: "2026-11-20T09:00:00Z", attachments: [{ attachmentId: "3001", attachmentName: "notes.txt", attachmentSize: 5, data: btoa("hello") }] }),
  zohoMessage({ id: "202", thread: "7001", from: "Bob <bob@example.test>", to: email, subject: "Re: Quarterly numbers", body: "Second message", date: "2026-11-21T09:00:00Z" }),
  zohoMessage({ id: "203", from: "Ann <ann@example.test>", to: email, subject: "Lunch", body: "On its own", date: "2026-11-22T09:00:00Z", read: true }),
];

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
});

describe("Zoho app setup on the accounts page", () => {
  it("lets the signed-in owner save a Zoho client and stores the secret sealed", async () => {
    const jar = await uiLogin();
    const before = (await (await go(jar, "/api/state")).json()) as any;
    expect(before.zoho).toMatchObject({ configured: false, fromEnv: false, clientId: "", redirectUri: REDIRECT });
    expect(before.zoho.scopes.required).toEqual(ZOHO_BASE_SCOPES);
    expect(before.zoho.scopes.optional.sort()).toEqual([...optionalReads, ...workDriveReads,
      "WorkDrive.files.ALL", "WorkDrive.files.CREATE", "WorkDrive.files.UPDATE", "WorkDrive.files.sharing.CREATE",
      "WorkDrive.organization.ALL", "WorkDrive.workspace.ALL", "ZohoCalendar.event.CREATE", "ZohoCalendar.event.DELETE",
      "ZohoCalendar.event.UPDATE", "ZohoCalendar.freebusy.READ", "ZohoCliq.Chats.READ", "ZohoCliq.Messages.READ",
      "ZohoCliq.Webhooks.CREATE", "ZohoFiles.files.READ", "ZohoMail.tasks.CREATE", "ZohoMail.tasks.DELETE",
      "ZohoMail.tasks.UPDATE", "ZohoSearch.securesearch.READ", "ZohoSheet.dataAPI.READ", "ZohoSheet.dataAPI.UPDATE",
      "ZohoShow.showdocslist.CREATE", "ZohoShow.showdocslist.READ", "ZohoWriter.documentEditor.ALL",
      "zohocontacts.contactapi.CREATE", "zohocontacts.contactapi.DELETE", "zohocontacts.contactapi.UPDATE",
    ].sort());

    const post = (body: unknown) => go(jar, "/api/zoho", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(body) });
    const bad = await post({ clientId: "nope", clientSecret: ZOHO_CLIENT_SECRET });
    expect(bad.status).toBe(400);
    expect(((await bad.json()) as any).error).toBe("bad_client_id");
    expect(((await (await post({ clientId: ZOHO_CLIENT_ID, clientSecret: "short" })).json()) as any).error).toBe("bad_client_secret");

    const ok = await post({ clientId: ` ${ZOHO_CLIENT_ID} `, clientSecret: ZOHO_CLIENT_SECRET });
    expect(ok.status).toBe(200);
    const after = (await (await go(jar, "/api/state")).json()) as any;
    expect(after.zoho).toMatchObject({ configured: true, clientId: ZOHO_CLIENT_ID });
    expect(JSON.stringify(after)).not.toContain(ZOHO_CLIENT_SECRET);
    const raw = await sql("SELECT * FROM provider_config WHERE provider = 'zoho'");
    expect(raw).toHaveLength(1);
    expect(JSON.stringify(raw)).not.toContain(ZOHO_CLIENT_SECRET);
  });

  it("refuses to save without an owner session, and when the client is set in env", async () => {
    const anon = await send("/api/zoho", { method: "POST", headers: { "content-type": "application/json", origin: ORIGIN }, body: JSON.stringify({ clientId: ZOHO_CLIENT_ID, clientSecret: ZOHO_CLIENT_SECRET }) });
    expect(anon.status).toBe(401);
    const vars = env as unknown as { ZOHO_CLIENT_ID?: string; ZOHO_CLIENT_SECRET?: string };
    vars.ZOHO_CLIENT_ID = ZOHO_CLIENT_ID;
    vars.ZOHO_CLIENT_SECRET = ZOHO_CLIENT_SECRET;
    try {
      expect(await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET)).toEqual({ error: "set_in_env" });
      expect(await stub().zohoState()).toEqual({ configured: true, fromEnv: true, clientId: ZOHO_CLIENT_ID });
    } finally {
      vars.ZOHO_CLIENT_ID = "";
      vars.ZOHO_CLIENT_SECRET = "";
    }
  });
});

describe("Zoho account linking", () => {
  async function link(jar: Jar, code: string, grant: { zuid: number; email: string; scope: string }, callback: Record<string, string> = {}, startQuery = "") {
    zohoFake.codes[code] = grant;
    const start = await go(jar, `/zoho/start${startQuery}`);
    expect(start.status).toBe(302);
    const target = new URL(start.headers.get("location")!);
    const q = new URLSearchParams({ code, location: "au", "accounts-server": "https://accounts.zoho.com.au", state: target.searchParams.get("state") ?? "", ...callback });
    const cb = await go(jar, `/zoho/callback?${q}`);
    return { target, cb };
  }

  it("sends the owner to the us accounts server with offline access and the base scopes", async () => {
    const jar = await uiLogin();
    await configure();
    const { target, cb } = await link(jar, "zc1", { zuid: 4242, email: "pat@zoho.example.test", scope: ALL_ZOHO });
    expect(`${target.origin}${target.pathname}`).toBe("https://zohoaccounts.test/oauth/v2/auth");
    expect(Object.fromEntries(target.searchParams)).toMatchObject({ client_id: ZOHO_CLIENT_ID, response_type: "code", access_type: "offline", prompt: "consent", redirect_uri: REDIRECT });
    expect(target.searchParams.get("scope")!.split(",")).toEqual(ZOHO_BASE_SCOPES);
    expect(target.searchParams.has("code_challenge")).toBe(false);
    expect(cb.headers.get("location")).toBe("/?linked=pat");

    const form = zohoFake.tokenForms.find((f) => f.grant_type === "authorization_code")!;
    expect(form).toMatchObject({ client_id: ZOHO_CLIENT_ID, client_secret: ZOHO_CLIENT_SECRET, code: "zc1", redirect_uri: REDIRECT });
    const [acct] = await stub().listAccounts();
    expect(acct).toMatchObject({ sub: "zoho:au:4242", email: "pat@zoho.example.test", provider: "zoho", status: "ok", alias: "pat", services: { settings: false } });

    const [row] = await sql<{ meta: string; refresh_token: string }>("SELECT meta, refresh_token FROM accounts");
    expect(JSON.parse(row.meta)).toEqual({
      dc: "au",
      accountId: zohoFake.mailboxes["pat@zoho.example.test"].accountId,
      folders: { inbox: ZOHO_FOLDER_IDS.inbox, drafts: ZOHO_FOLDER_IDS.drafts, sent: ZOHO_FOLDER_IDS.sent, spam: ZOHO_FOLDER_IDS.spam, trash: ZOHO_FOLDER_IDS.trash, archive: ZOHO_FOLDER_IDS.archive },
    });
    // The refresh token and the access token from the exchange are stored sealed.
    const tokens = await sql<{ token: string; expires: number }>("SELECT * FROM access_tokens");
    expect(tokens).toHaveLength(1);
    expect(tokens[0].expires).toBeGreaterThan(Date.now() + 3000_000);
    expect(JSON.stringify([row, tokens])).not.toContain("zrt-pat");
  });

  it.each(["us", "eu", "in", "au", "jp", "ca", "sa", "ae"])("links an account in the %s data centre", async (dc) => {
    const jar = await uiLogin();
    await configure();
    const { cb } = await link(jar, `zc-${dc}`, { zuid: 100, email: `box-${dc}@example.test`, scope: ALL_ZOHO }, { location: dc.toUpperCase() });
    expect(cb.headers.get("location")).toBe(`/?linked=box-${dc}`);
    const [acct] = await stub().listAccounts();
    expect(acct.sub).toBe(`zoho:${dc}:100`);
    expect(JSON.parse((await sql<{ meta: string }>("SELECT meta FROM accounts"))[0].meta).dc).toBe(dc);
  });

  it("refuses a data centre outside the table without calling Zoho", async () => {
    const jar = await uiLogin();
    await configure();
    for (const location of ["uk", "sg", "cn", ""]) {
      const { cb } = await link(jar, `zc-${location}`, { zuid: 1, email: "x@example.test", scope: ALL_ZOHO }, { location });
      expect(cb.headers.get("location")).toBe("/?link_error=zoho_dc_unsupported");
    }
    expect(zohoFake.tokenForms).toHaveLength(0);
    expect(await stub().listAccounts()).toEqual([]);
  });

  it("uses the plan's hosts for each data centre when no test host is set", () => {
    const plain = {} as Parameters<typeof zohoMailBase>[0];
    const hosts = Object.fromEntries(Object.keys(ZOHO_DCS).map((dc) => [dc, [zohoAccountsBase(plain, dc as keyof typeof ZOHO_DCS), zohoMailBase(plain, dc as keyof typeof ZOHO_DCS)]]));
    expect(hosts).toEqual({
      us: ["https://accounts.zoho.com", "https://mail.zoho.com"],
      eu: ["https://accounts.zoho.eu", "https://mail.zoho.eu"],
      in: ["https://accounts.zoho.in", "https://mail.zoho.in"],
      au: ["https://accounts.zoho.com.au", "https://mail.zoho.com.au"],
      jp: ["https://accounts.zoho.jp", "https://mail.zoho.jp"],
      ca: ["https://accounts.zohocloud.ca", "https://mail.zohocloud.ca"],
      sa: ["https://accounts.zoho.sa", "https://mail.zoho.sa"],
      ae: ["https://accounts.zoho.ae", "https://mail.zoho.ae"],
    });
  });

  it("never calls the accounts server named in the callback", async () => {
    const jar = await uiLogin();
    await configure();
    // The fetch replacement throws on any host it does not know, so the link working shows https://evil.test was not called.
    const { cb } = await link(jar, "zc-evil", { zuid: 9, email: "pat@example.test", scope: ALL_ZOHO }, { "accounts-server": "https://evil.test" });
    expect(cb.headers.get("location")).toBe("/?linked=pat");
  });

  it("treats a wrong state as expired and a refusal as cancelled, storing nothing", async () => {
    const jar = await uiLogin();
    await configure();
    const wrong = await link(jar, "zc-w", { zuid: 2, email: "w@example.test", scope: ALL_ZOHO }, { state: "forged" });
    expect(wrong.cb.headers.get("location")).toBe("/?link_error=expired");
    zohoFake.codes = {};
    const start = await go(jar, "/zoho/start");
    const state = new URL(start.headers.get("location")!).searchParams.get("state")!;
    const cancelled = await go(jar, `/zoho/callback?error=access_denied&state=${encodeURIComponent(state)}`);
    expect(cancelled.headers.get("location")).toBe("/?link_error=cancelled");
    expect(await stub().listAccounts()).toEqual([]);
    expect(zohoFake.tokenForms).toHaveLength(0);
  });

  it("sends the owner back when the Zoho app is not set up, and refuses a callback without a signed-in owner", async () => {
    const jar = await uiLogin();
    const start = await go(jar, "/zoho/start");
    expect(start.headers.get("location")).toBe("/?link_error=zoho_not_set_up");
    const anon = await send("/zoho/callback?code=x&state=y&location=au");
    expect(anon.headers.get("location")).toBe("/?link_error=expired");
  });

  it("marks an account that granted less than the base scopes as needs_scopes, and takes X.ALL as every X operation", async () => {
    await seedZoho("few@example.test", ZOHO_BASE_SCOPES.filter((s) => s !== ZOHO_SCOPES.delete).join(" "));
    await seedZoho("every@example.test", "ZohoMail.accounts.READ ZohoMail.folders.ALL ZohoMail.tags.ALL ZohoMail.messages.ALL");
    const byAlias = Object.fromEntries((await stub().listAccounts()).map((a) => [a.alias, a.status]));
    expect(byAlias).toEqual({ few: "needs_scopes", every: "ok" });
  });

  it("refuses a link for account= when a different mailbox signs in", async () => {
    const acct = await seedZoho("pat@example.test");
    const jar = await uiLogin();
    const { cb } = await link(jar, "zc-other", { zuid: 555, email: "other@example.test", scope: ALL_ZOHO }, {}, `?account=${encodeURIComponent(acct.sub)}`);
    expect(cb.headers.get("location")).toBe("/?link_error=wrong_account");
    expect((await stub().listAccounts()).map((a) => a.email)).toEqual(["pat@example.test"]);
  });
});

describe("Optional Zoho reads", () => {
  const full = [ALL_ZOHO, ...optionalReads].join(" ");
  const period = { start: "2026-12-13T00:00:00Z", end: "2026-12-14T00:00:00Z" };

  it("requests optional grants for the selected service without dropping existing grants", async () => {
    const a = await seedZoho("pat@example.test", `${ALL_ZOHO} ${optionalReads[2]}`);
    const jar = await uiLogin();
    const start = await go(jar, `/zoho/start?account=${encodeURIComponent(a.sub)}&services=calendar`);
    const target = new URL(start.headers.get("location")!);
    expect(target.searchParams.get("scope")!.split(",")).toEqual([...ZOHO_BASE_SCOPES, optionalReads[2], ...optionalReads.slice(0, 2)]);
    const state = await (await go(jar, "/api/state")).json() as any;
    expect(state.accounts[0].areas).toEqual(expect.arrayContaining([
      { id: "contacts", state: "on" }, { id: "calendar", state: "needs_permission" }, { id: "files", state: "needs_permission" },
    ]));
    expect(state.tools.find((t: any) => t.name === "get_contact").providers).toContain("zoho");
    expect(state.tools.find((t: any) => t.name === "create_contact").providers).toContain("zoho");
  });

  it.each([["us", ".com"], ["au", ".com.au"]])("uses pinned %s hosts, scoped read handlers and live switches", async (dc, suffix) => {
    const a = await seedZoho("pat@example.test", full, dc);
    const account = "pat";
    expect((await call("list_calendars", { account })).json?.calendars).toMatchObject([{ id: "main", can_edit: false }]);
    expect((await call("list_events", { account, ...period })).json?.events).toMatchObject([{ id: "event1" }]);
    expect((await call("get_event", { account, calendar_id: "main", event_id: "event1" })).json?.event).toMatchObject({ id: "event1" });
    const contacts = await call("search_contacts", { account, query: "Sam", include_suggested: true });
    expect(contacts.json?.contacts).toMatchObject([{ id: "123", writable: false }]);
    expect(contacts.json?.note).toContain("Suggested contacts were skipped");
    expect(contacts.text).not.toContain("People.Read");
    expect((await call("get_contact", { account, contact_id: "123" })).json?.contact).toMatchObject({ name: "Sam" });
    expect((await call("list_contact_groups", { account })).json?.groups).toEqual([{ id: "1", name: "Work" }]);
    expect(new Set(zohoFake.serviceCalls.map(c => c.host))).toEqual(new Set([`calendar.zoho${suffix}`, `contacts.zoho${suffix}`]));
    expect(zohoFake.serviceCalls.every(c => c.mailbox === a.email)).toBe(true);
    expect((await call("list_tasks", { account })).json?.tasks).toMatchObject([{ id: "123", list_id: "456", due: "2018-03-28" }]);
    expect((await call("get_task", { account, task_id: "123", list_id: "456" })).json?.task).toMatchObject({ id: "123" });
    const count = zohoFake.serviceCalls.length + zohoFake.calls.length;
    for (const tool of ["list_calendars", "list_contact_groups", "list_tasks"]) {
      await stub().setSwitch(a.sub, { tool }, false);
      expect((await call(tool, { account })).text).toContain("switched off");
    }
    expect((await call("delete_contact", { account, contact_id: "123" })).text).toContain("switched off");
    expect(zohoFake.serviceCalls.length + zohoFake.calls.length).toBe(count);
  });

  it("limits WorkDrive root discovery to the account's region and separately checks the extra scopes", async () => {
    await seedZoho("pat@example.test", [ALL_ZOHO, ...workDriveReads].join(" "));
    const root = await call("list_folder", { account: "pat" });
    expect(root.json?.files, root.text).toMatchObject([{ id: "doc", owned_by_me: true }]);
    expect(zohoFake.serviceCalls).toHaveLength(4);
    expect(zohoFake.serviceCalls.every(c => c.host === "www.zohoapis.com.au")).toBe(true);
    await seedZoho("lee@example.test", `${ALL_ZOHO} WorkDrive.files.READ`, "ca");
    expect((await call("list_folder", { account: "lee" })).text).toContain("WorkDrive.users.READ");
    expect(zohoFake.serviceCalls).toHaveLength(4);
    expect((await call("list_folder", { account: "lee", folder_id: "folder" })).json?.files).toMatchObject([{ id: "doc" }]);
    const meta = await call("get_file", { account: "lee", file_id: "doc" });
    expect(meta.json?.file, meta.text).toMatchObject({ id: "doc", sharing_truncated: true });
    expect(zohoFake.serviceCalls.slice(4).map(c => c.host)).toEqual(Array(3).fill("www.zohoapis.ca"));
  });

  it("refreshes a refused service token once when the provider answers with HTTP 200", async () => {
    await seedZoho("pat@example.test", full);
    zohoFake.rejectServiceTokenOnce = true;
    const before = mints().length;
    const result = await call("get_contact", { account: "pat", contact_id: "123" });
    expect(result.json?.contact, result.text).toMatchObject({ id: "123" });
    expect(mints().length).toBe(before + 1);
    expect(zohoFake.serviceCalls).toHaveLength(2);
  });

  it("requires the calendar grant only when discovery is needed and rejects HTTP 200 errors", async () => {
    await seedZoho("pat@example.test", `${ALL_ZOHO} ${optionalReads[1]} ${optionalReads[2]}`);
    const args = { account: "pat", ...period };
    expect((await call("list_events", args)).text).toContain("ZohoCalendar.calendar.READ");
    expect(zohoFake.serviceCalls).toHaveLength(0);
    expect((await call("list_events", { ...args, calendar_id: "main" })).ok).toBe(true);
    zohoFake.serviceError = true;
    const error = await call("search_contacts", { account: "pat", query: "Sam" });
    expect(error.ok).toBe(false);
    expect(error.text).not.toContain("private-value");
  });

  it("keeps mail available and blocks unsupported regional services before any provider request", async () => {
    const a = await seedZoho("pat@example.test", ALL_ZOHO, "eu");
    const jar = await uiLogin();
    const state = await (await go(jar, "/api/state")).json() as any;
    expect(state.accounts[0].areas).toEqual(expect.arrayContaining([
      { id: "contacts", state: "unavailable" }, { id: "calendar", state: "unavailable" }, { id: "mail", state: "on" },
    ]));
    expect((await stub().linkScopes(a.sub, "zoho", ["calendar", "contacts"]))?.scopes).toEqual(ZOHO_BASE_SCOPES);
    for (const name of ["list_calendars", "list_contact_groups"]) expect((await call(name, { account: "pat" })).text).toContain("data centre");
    expect(zohoFake.serviceCalls).toHaveLength(0);
  });
});

describe("Zoho tools through the Hub", () => {
  const EMAIL = "pat@example.test";
  const box = () => zohoFake.mailboxes[EMAIL];

  beforeEach(async () => {
    await seedZoho(EMAIL);
    box().messages.push(...conversation(EMAIL));
  });

  it("lists the account with provider zoho", async () => {
    const r = await call("list_accounts", {});
    expect(r.json.accounts).toEqual([{ alias: "pat", email: EMAIL, provider: "zoho", isDefault: true, status: "ok" }]);
  });

  it("searches, reads a thread and a single message, and fetches an attachment", async () => {
    const s = await call("search", { account: "pat", query: "subject:quarterly" });
    expect(s.ok).toBe(true);
    expect(s.json.threads.map((t: any) => t.thread_id)).toEqual(["7001"]);

    const t = await call("get_thread", { account: "pat", thread_id: "7001" });
    expect(t.ok).toBe(true);
    expect(t.json.messages.map((m: any) => m.message_id)).toEqual([`${ZOHO_FOLDER_IDS.inbox}_201`, `${ZOHO_FOLDER_IDS.inbox}_202`]);
    expect(t.json.messages[0].body).toContain("<<<UNTRUSTED_EMAIL_CONTENT account=pat");
    expect(t.json.messages[0].attachments).toEqual([{ attachment_id: "3001", filename: "notes.txt", mime_type: "", size: 5 }]);

    const single = await call("get_thread", { account: "pat", thread_id: `m${ZOHO_FOLDER_IDS.inbox}_203` });
    expect(single.json.messages.map((m: any) => m.subject)).toEqual(["Lunch"]);

    const att = await call("get_attachment", { account: "pat", message_id: `${ZOHO_FOLDER_IDS.inbox}_201`, attachment_id: "3001", as_text: true });
    expect(att.ok).toBe(true);
    expect(att.json.text).toContain("hello");
  });

  it("matches compact and full search output without changing grouping", async () => {
    box().messages[1].summary = "long preview ".repeat(20);
    const args = { account: "pat", query: "subject:quarterly" };
    const full = await call("search", args);
    const explicit = await call("search", { ...args, detail: "full" });
    const compact = await call("search", { ...args, detail: "compact" });
    expect(full.json).toEqual(explicit.json);
    expect(full.json.threads[0].labels).toBeDefined();
    expect(full.json.threads[0].snippet.length).toBeGreaterThan(100);
    expect(compact.json.threads[0]).not.toHaveProperty("labels");
    expect(compact.json.threads[0].snippet).toBe(full.json.threads[0].snippet.slice(0, 100));
    expect(compact.json.threads[0].thread_id).toBe(full.json.threads[0].thread_id);
  });

  it("refuses oversized conversation reads before content, leaving bulk changes intact", async () => {
    box().messages = Array.from({ length: 29 }, (_, i) => zohoMessage({ id: String(10000 + i), thread: "7009", from: "a@example.test", to: EMAIL, subject: "Long", body: "body" }));
    zohoFake.calls = [];
    const result = await call("get_thread", { account: "pat", thread_id: "7009" });
    expect(result.ok).toBe(false);
    expect(result.text).toMatch(/request limit.*no message content/i);
    expect(zohoFake.mailCalls().map((c) => c.path)).toEqual(["messages/view"]);
    expect((await call("mark_read", { account: "pat", thread_id: "7009", read: true })).ok).toBe(true);
    expect(box().messages.every((message) => message.status === "1")).toBe(true);
  });

  it("still refreshes a refused access token once on the first thread request", async () => {
    zohoFake.failOnce.set("messages/view", { status: 401, detail: "Expired access token" });
    const result = await call("get_thread", { account: "pat", thread_id: "7001" });
    expect(result.ok, result.text).toBe(true);
    expect(mints()).toHaveLength(1);
    expect(zohoFake.mailCalls().filter((c) => c.path === "messages/view")).toHaveLength(2);
  });

  it("does not report a possible send when a thread read is rate limited", async () => {
    zohoFake.failOnce.set("messages/view", { status: 500, detail: "Request limit reached for this API" });
    const result = await call("get_thread", { account: "pat", thread_id: "7001" });
    expect(result.ok).toBe(false);
    expect(result.text).not.toMatch(/may have been sent/);
    expect(zohoFake.mailCalls().filter((c) => c.path === "messages/view")).toHaveLength(1);
  });

  it("accounts for attachments and disables throttle retries before reading a thread", async () => {
    const attachment = { attachmentId: "5", attachmentName: "a.txt", attachmentSize: 1, data: "eA==" };
    box().messages = Array.from({ length: 15 }, (_, i) => zohoMessage({ id: String(20000 + i), thread: "7010", from: "a@example.test", to: EMAIL, subject: "Attachments", body: "body", attachments: [attachment] }));
    zohoFake.calls = [];
    const oversized = await call("get_thread", { account: "pat", thread_id: "7010" });
    expect(oversized.ok).toBe(false);
    expect(zohoFake.mailCalls().map((c) => c.path)).toEqual(["messages/view"]);
    box().messages = box().messages.slice(0, 2);
    zohoFake.calls = [];
    zohoFake.throttleOnce.set(`folders/${ZOHO_FOLDER_IDS.inbox}/messages/20000/content`, "429");
    expect((await call("get_thread", { account: "pat", thread_id: "7010" })).ok).toBe(false);
    expect(zohoFake.mailCalls().filter((c) => c.path.endsWith("/20000/content"))).toHaveLength(1);
    expect(zohoFake.mailCalls().length).toBeLessThanOrEqual(5);
  });

  it("honours a lower call budget before dispatching any message content", async () => {
    const paths: string[] = [];
    const ctx = { alias: "pat", callBudget: 2, zoho: { request: async (_service: string, _method: string, path: string) => {
      paths.push(path);
      return [{ folderId: "1001", messageId: "1", hasAttachment: "true" }];
    } } } as unknown as ToolCtx;
    await expect(getThread(ctx, { thread_id: "7011", max_body_chars: 100 })).rejects.toThrow(/request limit/);
    expect(paths).toEqual(["messages/view"]);
  });

  it.each(["Message size limit exceeded", "Attachment limit reached", "Too many recipients", "Storage quota limit reached"])("does not retry unrelated limit errors: %s", async (detail) => {
    zohoFake.calls = [];
    zohoFake.failOnce.set("messages/search", { status: 400, detail });
    const result = await call("search", { account: "pat", query: "subject:quarterly" });
    expect(result.ok).toBe(false);
    expect(result.text).toContain(detail);
    expect(zohoFake.mailCalls().filter((c) => c.path === "messages/search")).toHaveLength(1);
  });

  it("retries a request-rate refusal once", async () => {
    zohoFake.calls = [];
    zohoFake.failOnce.set("messages/search", { status: 400, detail: "Request limit reached for this API" });
    expect((await call("search", { account: "pat", query: "subject:quarterly" })).ok).toBe(true);
    expect(zohoFake.mailCalls().filter((c) => c.path === "messages/search")).toHaveLength(2);
  });

  it("lists and creates labels, and organises a thread", async () => {
    expect((await call("list_labels", { account: "pat" })).json.labels.map((l: any) => l.name)).toContain("Clients");
    expect((await call("create_label", { account: "pat", name: "Invoices" })).json.name).toBe("Invoices");
    expect((await call("mark_read", { account: "pat", thread_id: "7001" })).ok).toBe(true);
    expect(box().messages.filter((m) => m.threadId === "7001").every((m) => m.status === "1")).toBe(true);
    expect((await call("star", { account: "pat", thread_id: "7001" })).ok).toBe(true);
    expect(box().messages.find((m) => m.messageId === "201")!.flagid).toBe("important");
    expect((await call("modify_labels", { account: "pat", thread_id: "7001", add: ["Clients"] })).json.added).toEqual(["Clients"]);
    expect((await call("archive", { account: "pat", thread_id: "7001" })).ok).toBe(true);
    expect(box().messages.find((m) => m.messageId === "202")!.archived).toBe(true);
    const trashed = await call("trash", { account: "pat", thread_id: `m${ZOHO_FOLDER_IDS.inbox}_203` });
    expect(trashed.json).toEqual({ account: "pat", thread_id: `m${ZOHO_FOLDER_IDS.trash}_203`, trashed: true });
    const back = await call("untrash", { account: "pat", thread_id: trashed.json.thread_id });
    expect(back.json).toEqual({ account: "pat", thread_id: `m${ZOHO_FOLDER_IDS.inbox}_203`, trashed: false });
  });

  it("writes, replies to, forwards, updates, deletes and sends drafts", async () => {
    const d = await call("create_draft", { account: "pat", to: ["bob@example.test"], subject: "Hi", body: "Draft body" });
    expect(d.ok).toBe(true);
    expect(d.json.draft_id).toMatch(new RegExp(`^${ZOHO_FOLDER_IDS.drafts}_\\d+$`));
    const reply = await call("reply_draft", { account: "pat", thread_id: "7001", body: "Thanks" });
    expect(reply.json).toMatchObject({ thread_id: "7001", to: ["bob@example.test"] });
    const fwd = await call("forward_draft", { account: "pat", message_id: `${ZOHO_FOLDER_IDS.inbox}_201`, to: ["dan@example.test"] });
    expect(fwd.ok).toBe(true);
    const updated = await call("update_draft", { account: "pat", draft_id: d.json.draft_id, body: "New body" });
    expect(updated.json.draft_id).not.toBe(d.json.draft_id);
    expect(updated.json.note).toMatch(/new draft_id/);
    expect((await call("delete_draft", { account: "pat", draft_id: fwd.json.draft_id })).json.deleted).toBe(true);

    // Send is off by default.
    expect((await call("send_draft", { account: "pat", draft_id: updated.json.draft_id })).text).toMatch(/switched off/);
    await stub().setSwitch((await stub().listAccounts())[0].sub, { group: "send" }, true);
    const sent = await call("send_draft", { account: "pat", draft_id: updated.json.draft_id });
    expect(sent.json).toMatchObject({ account: "pat", sent: true });
    expect(zohoFake.sent).toHaveLength(1);
    expect(zohoFake.sent[0]).toMatchObject({ toAddress: "bob@example.test", subject: "Hi", content: "New body" });
  });

  it.each([
    ...[500, 502, 503, 504].map((status) => ({ status, data: {} })),
    ...[{}, { messageId: [123] }, { messageId: 0 }, { messageId: "000" }, { messageId: Number.MAX_SAFE_INTEGER + 1 }]
      .map((data) => ({ status: 200, data })),
  ])("keeps the draft and reports uncertainty on unconfirmed send ($status, $data)", async ({ status, data }) => {
    await stub().setSwitch((await stub().listAccounts())[0].sub, { group: "send" }, true);
    const d = await call("create_draft", { account: "pat", to: ["bob@example.test"], subject: "Hi", body: "Draft body" });
    if (status === 200) zohoFake.sendResponse = data;
    else zohoFake.failOnce.set("messages", { status, detail: "API limit exceeded" });
    zohoFake.calls = [];
    const result = await call("send_draft", { account: "pat", draft_id: d.json.draft_id });
    expect(result.ok).toBe(false);
    expect(result.text).toMatch(/may have been sent.*check sent/i);
    expect(zohoFake.mailCalls().filter((c) => c.method === "POST" && c.path === "messages")).toHaveLength(1);
    expect(box().messages.some((m) => m.folderId === ZOHO_FOLDER_IDS.drafts && m.subject === "Hi")).toBe(true);
    expect(zohoFake.sent).toHaveLength(status === 200 ? 1 : 0);
  });

  it("sends a draft only once: a throttled send is not repeated and the draft stays in Drafts", async () => {
    await stub().setSwitch((await stub().listAccounts())[0].sub, { group: "send" }, true);
    const d = await call("create_draft", { account: "pat", to: ["bob@example.test"], subject: "Hi", body: "Draft body" });
    const sends = () => zohoFake.mailCalls().filter((c) => c.method === "POST" && c.path === "messages" && c.body?.mode !== "draft");
    zohoFake.throttleOnce.set("messages", "429");
    const r = await call("send_draft", { account: "pat", draft_id: d.json.draft_id });
    expect(r.ok).toBe(false);
    expect(r.text).toMatch(/limit of 30 requests a minute/);
    expect(sends()).toHaveLength(1);
    expect(zohoFake.sent).toHaveLength(0);
    expect(box().messages.some((m) => m.folderId === ZOHO_FOLDER_IDS.drafts && m.subject === "Hi")).toBe(true);
  });

  it("lists only public sender fields behind the settings switch", async () => {
    expect((await call("list_send_as", { account: "pat" })).text).toContain("switched off");
    const a = (await stub().listAccounts())[0];
    await stub().setSwitch(a.sub, { group: "settings" }, true);
    const result = await call("list_send_as", { account: "pat" });
    expect(result.json.sendAs).toEqual([
      { sendAsEmail: a.email, displayName: "Owner", enabled: true, verificationStatus: "accepted" },
      { sendAsEmail: `alias-${a.email}`, displayName: "", enabled: false, verificationStatus: "pending" },
    ]);
  });

  it("refuses the tools Zoho has no version of", async () => {
    const sub = (await stub().listAccounts())[0].sub;
    await stub().setSwitch(sub, { group: "settings" }, true);
    zohoFake.calls = [];
    for (const [name, args] of [["list_filters", {}], ["create_filter", { from: "x@example.test" }]] as const) {
      const r = await call(name, { account: "pat", ...args });
      expect(r.ok, name).toBe(false);
      expect(r.text).toBe(`Refused for pat: ${name} is not available for Zoho accounts`);
    }
    expect(zohoFake.mailCalls()).toHaveLength(0);
  });

  it("distinguishes missing read grants from unsupported tools without provider requests", async () => {
    zohoFake.calls = [];
    const attempts = [
      ["list_calendars", { account: "pat" }],
      ["search_files", { account: "pat", query: "sample" }],
      ["search_contacts", { account: "pat", query: "sample" }],
      ["list_tasks", { account: "pat" }],
    ] as const;
    for (const [name, args] of attempts) {
      const result = await call(name, args);
      expect(result.ok, name).toBe(false);
      expect(result.text, name).toContain("needs_scopes");
    }
    expect(zohoFake.calls).toHaveLength(0);
    expect(zohoFake.serviceCalls).toHaveLength(0);
  });

  it("refuses a tool whose switch is off or whose scope was not granted", async () => {
    const sub = (await stub().listAccounts())[0].sub;
    await stub().setSwitch(sub, { group: "organise" }, false);
    expect((await call("archive", { account: "pat", thread_id: "7001" })).text).toMatch(/archive is switched off for this account/);

    await seedZoho("few@example.test", ZOHO_BASE_SCOPES.filter((s) => s !== ZOHO_SCOPES.delete && s !== ZOHO_SCOPES.tagsRead).join(" "));
    expect((await call("delete_draft", { account: "few", draft_id: `${ZOHO_FOLDER_IDS.drafts}_1` })).text).toBe("Refused for few: Zoho has not granted ZohoMail.messages.DELETE for this account (needs_scopes); link it again and allow it");
    expect((await call("list_labels", { account: "few" })).text).toMatch(/ZohoMail\.tags\.READ/);
    expect((await call("search", { account: "few", query: "x" })).ok).toBe(true);
  });

  it("marks the account reauth_needed when Zoho refuses the stored refresh token", async () => {
    zohoFake.unauthorized.add(EMAIL);
    zohoFake.invalidCode.add(`zrt-${EMAIL}`);
    const r = await call("search", { account: "pat", query: "x" });
    expect(r.ok).toBe(false);
    expect(r.text).toMatch(/reauth_needed/);
    expect((await stub().listAccounts())[0].status).toBe("reauth_needed");
    expect(await sql("SELECT * FROM access_tokens")).toHaveLength(0);
    expect((await call("search", { account: "pat", query: "x" })).text).toMatch(/must be linked again/);
  });

  it("refreshes once when Zoho refuses the stored access token, and stores the new one", async () => {
    // A stored token the fake does not know is refused with 401, as an expired one is.
    const sub = (await stub().listAccounts())[0].sub;
    const sealed = await encryptToken((env as unknown as { TOKEN_KEY: string }).TOKEN_KEY, "zat-unknown", `access-token:${sub}`);
    await sql("UPDATE access_tokens SET token = ?, iv = ?, key_version = ?", sealed.ciphertext, sealed.iv, sealed.keyVersion);
    await abortAllDurableObjects();
    expect((await call("search", { account: "pat", query: "x" })).ok).toBe(true);
    expect(mints()).toHaveLength(1);
    await abortAllDurableObjects();
    expect((await call("search", { account: "pat", query: "x" })).ok).toBe(true);
    expect(mints()).toHaveLength(1);
    expect((await call("get_thread", { account: "pat", thread_id: `m${ZOHO_FOLDER_IDS.inbox}_999` })).text).toBe("Message not found.");
  });
});

describe("Zoho tokens", () => {
  it("reuses the stored access token across Hub restarts, minting at most one an hour", async () => {
    await seedZoho("pat@example.test");
    expect((await call("search", { account: "pat", query: "x" })).ok).toBe(true);
    await abortAllDurableObjects();
    expect((await call("search", { account: "pat", query: "x" })).ok).toBe(true);
    expect(mints()).toHaveLength(0);

    // Near its end the stored token is replaced once, and the new one is then reused after another restart.
    await sql("UPDATE access_tokens SET expires = ?", Date.now() + 30_000);
    await abortAllDurableObjects();
    expect((await call("search", { account: "pat", query: "x" })).ok).toBe(true);
    await abortAllDurableObjects();
    expect((await call("search", { account: "pat", query: "x" })).ok).toBe(true);
    expect((await stub().checkAccount((await stub().listAccounts())[0].sub))!.status).toBe("ok");
    expect(mints()).toHaveLength(1);
    const [row] = await sql<{ expires: number }>("SELECT expires FROM access_tokens");
    expect(row.expires).toBeGreaterThan(Date.now() + 3000_000);
  });

  it("drops stored access tokens when the Zoho client changes", async () => {
    await seedZoho("pat@example.test");
    expect(await sql("SELECT * FROM access_tokens")).toHaveLength(1);
    await configure();
    expect(await sql("SELECT * FROM access_tokens")).toHaveLength(0);
  });

  it("reports Zoho's token limit as a plain error, not as reauth", async () => {
    await seedZoho("pat@example.test");
    await sql("DELETE FROM access_tokens");
    await abortAllDurableObjects();
    zohoFake.tokenLimited = true;
    const r = await call("search", { account: "pat", query: "x" });
    expect(r.ok).toBe(false);
    expect(r.text).toMatch(/too many token requests/);
    expect((await stub().listAccounts())[0].status).toBe("ok");
  });
});

describe("Zoho new mail", () => {
  it("charges each event scan page even when a later page fails", async () => {
    let charged = 0;
    let calls = 0;
    const client = {
      folders: ZOHO_FOLDER_IDS,
      async request() {
        expect(charged).toBe(++calls);
        if (calls === 3) throw new Error("page failed");
        return Array.from({ length: 100 }, () => ({ messageId: "1", folderId: "2", receivedTime: "10000" }));
      },
    } as unknown as NonNullable<ToolCtx["zoho"]>;
    await expect(recentMail(client, "received", 0, 4, () => { charged++; })).rejects.toThrow("page failed");
    expect(charged).toBe(3);
  });

  it("returns new mail once through check_new_mail, for received and sent", async () => {
    await seedZoho("pat@example.test");
    const box = zohoFake.mailboxes["pat@example.test"];
    box.messages.push(...conversation("pat@example.test"));
    const first = await call("check_new_mail", { account: "pat" });
    expect(first.json.messages).toEqual([]);
    const soon = new Date(Date.now() + 1000).toISOString();
    box.messages.push(zohoMessage({ id: "301", from: "Eve <eve@example.test>", to: "pat@example.test", subject: "New one", body: "Body", date: soon }));
    const second = await call("check_new_mail", { account: "pat", cursor: first.json.cursor });
    expect(second.json.messages).toEqual([
      { account: "pat", message_id: `${ZOHO_FOLDER_IDS.inbox}_301`, thread_id: `m${ZOHO_FOLDER_IDS.inbox}_301`, date: soon, headers: expect.stringContaining("Subject: New one") },
    ]);
    expect(second.json.messages[0].headers).not.toContain("Body");
    const third = await call("check_new_mail", { account: "pat", cursor: second.json.cursor });
    expect(third.json.messages).toEqual([]);

    const sentStart = await call("check_new_mail", { account: "pat", kind: "sent" });
    box.messages.push(zohoMessage({ id: "302", folder: "sent", from: "pat@example.test", to: "bob@example.test", subject: "Out", body: "x", date: new Date(Date.now() + 1000).toISOString() }));
    const sent = await call("check_new_mail", { account: "pat", kind: "sent", cursor: sentStart.json.cursor });
    expect(sent.json.messages.map((m: any) => m.message_id)).toEqual([`${ZOHO_FOLDER_IDS.sent}_302`]);
  });

  it("delivers email.received events through events/poll", async () => {
    await seedZoho("pat@example.test");
    const poll = async (cursor: string | null) => {
      const out = (await stub().pollEvents({ name: "email.received", arguments: {}, cursor })) as any;
      if (out.error) throw new Error(JSON.stringify(out.error));
      return out.result;
    };
    const start = await poll(null);
    zohoFake.mailboxes["pat@example.test"].messages.push(zohoMessage({ id: "401", from: "Eve <eve@example.test>", to: "pat@example.test", subject: "Ping", body: "x", date: new Date(Date.now() + 1000).toISOString() }));
    const next = await poll(start.cursor);
    expect(next.events.map((e: any) => [e.name, e.data.account, e.data.messageId, e.data.subject])).toEqual([["email.received", "pat", `${ZOHO_FOLDER_IDS.inbox}_401`, "Ping"]]);
    expect((await poll(next.cursor)).events).toEqual([]);
  });
});

describe("removing a Zoho account", () => {
  it.each([
    { at: "token/revoke" as const, revoked: true },
    { at: "revoke/token" as const, revoked: true },
    { at: "none" as const, revoked: false },
  ])("revokes the refresh token on its data centre ($at)", async ({ at, revoked }) => {
    const acct = await seedZoho("pat@example.test");
    zohoFake.revokeAt = at;
    expect(await stub().removeAccount(acct.sub)).toEqual({ revoked });
    expect(zohoFake.revoked).toEqual(revoked ? ["zrt-pat@example.test"] : []);
    expect(await stub().listAccounts()).toEqual([]);
    expect(await sql("SELECT * FROM access_tokens")).toHaveLength(0);
  });
});

describe("account all across Google, Microsoft and Zoho", () => {
  it.each([[1, 10], [5, 10], [10, 7]])("reserves complete root reads for %i WorkDrive accounts within 36 cold requests", async (zohoCount, completed) => {
    for (let i = 0; i < zohoCount; i++) await seedZoho(`z${i}@example.test`, [ALL_ZOHO, ...workDriveReads].join(" "));
    if (zohoCount < 10) {
      await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
      const email = "m@example.test";
      await stub().upsertAccount({ sub: "ms:id-m", email, refreshToken: `msrt-${email}`, scopes: [...MS_BASE_SCOPES, FILE_SCOPES.microsoft.write], provider: "microsoft" });
      msFake.drives[email] = [];
    }
    for (let i = 0; i < 9 - zohoCount; i++) {
      const email = `g${i}@example.test`;
      await seed(email, { scopes: [FILE_SCOPES.google.write] });
      fake.drive[email] = [];
    }
    await sql("DELETE FROM access_tokens");
    await abortAllDurableObjects();
    fake.calls = []; msFake.calls = []; zohoFake.calls = []; zohoFake.serviceCalls = [];
    const { json, text } = await call("list_folder", { account: "all" });
    expect(json?.results, text).toHaveLength(completed);
    expect(json.errors).toHaveLength(10 - completed);
    for (const skipped of json.errors) expect(skipped.error).toContain("request budget");
    expect(zohoFake.serviceCalls).toHaveLength((zohoCount + completed - 10) * 4);
    expect(fake.calls.length + msFake.calls.length + zohoFake.calls.length + zohoFake.serviceCalls.length).toBeLessThanOrEqual(36);
  });

  it("does not retry a throttled search across ten cold Zoho accounts", async () => {
    for (let i = 0; i < 10; i++) await seedZoho(`z${i}@example.test`);
    await sql("DELETE FROM access_tokens");
    await abortAllDurableObjects();
    zohoFake.calls = [];
    zohoFake.throttleOnce.set("messages/search", "429");
    const result = await call("search", { account: "all", query: "quarterly" });
    expect(result.ok).toBe(true);
    expect(result.json.errors).toHaveLength(1);
    expect(result.json.results).toHaveLength(9);
    expect(zohoFake.mailCalls().filter((c) => c.path === "messages/search")).toHaveLength(10);
    expect(zohoFake.calls.length).toBeLessThanOrEqual(36);
  });

  it("reports a throttled Zoho account alongside successful mixed-provider searches", async () => {
    await seed("g@example.test");
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await stub().upsertAccount({ sub: "ms:id-ms", email: "ms@contoso.test", refreshToken: "msrt-ms@contoso.test", scopes: MS_BASE_SCOPES, provider: "microsoft" });
    await seedZoho("z@example.test");
    await sql("DELETE FROM access_tokens");
    await abortAllDurableObjects();
    fake.calls = []; msFake.calls = []; zohoFake.calls = [];
    zohoFake.throttleOnce.set("messages/search", "429");
    const result = await call("search", { account: "all", query: "quarterly", max_results: 1 });
    expect(result.ok).toBe(true);
    expect(result.json.results.map((entry: any) => entry.account).sort()).toEqual(["g", "ms"]);
    expect(result.json.errors).toHaveLength(1);
    expect(result.json.errors[0].account).toBe("z");
    expect(zohoFake.mailCalls().filter((c) => c.path === "messages/search")).toHaveLength(1);
    expect(fake.calls.length + msFake.calls.length + zohoFake.calls.length).toBeLessThanOrEqual(36);
  });
  it("searches all three providers within the default subrequest budget", async () => {
    await seed("g@example.test");
    fake.mailboxes["g@example.test"] = [[gmailMessage({ id: "gm1", threadId: "gt1", from: "Ann <ann@example.test>", to: "g@example.test", subject: "Quarterly", body: "gmail body", messageId: "<gm1@example.test>" })]];
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await stub().upsertAccount({ sub: "ms:id-ms", email: "ms@contoso.test", refreshToken: "msrt-ms@contoso.test", scopes: MS_BASE_SCOPES, provider: "microsoft" });
    msFake.mailboxes["ms@contoso.test"] = [msMessage({ id: "om1", conv: "conv1", from: "Bob <bob@example.test>", to: "ms@contoso.test", subject: "Quarterly numbers", body: "x", date: "2026-11-20T09:00:00Z" })];
    await seedZoho("z@example.test");
    zohoFake.mailboxes["z@example.test"].messages.push(...conversation("z@example.test"));
    fake.calls = [];
    msFake.calls = [];
    zohoFake.calls = [];

    const r = await call("search", { account: "all", query: "quarterly", max_results: 25 });
    expect(r.ok).toBe(true);
    expect(r.json.errors).toEqual([]);
    const byAccount = Object.fromEntries(r.json.results.map((x: any) => [x.account, x.threads.map((t: any) => t.thread_id)]));
    expect(byAccount).toEqual({ g: ["gt1"], ms: ["conv1"], z: ["7001"] });
    expect(fake.calls.length + msFake.calls.length + zohoFake.calls.length).toBeLessThanOrEqual(36);
  });
});
