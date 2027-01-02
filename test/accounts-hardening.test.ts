import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { HttpResponse, http } from "msw";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { CALENDAR_SCOPES } from "../src/calendar-tools";
import { CHAT_SCOPES } from "../src/chat-tools";
import { DOCS_SCOPES } from "../src/docs-tools";
import type { Env } from "../src/env";
import { TokenCache } from "../src/gmail";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { SHEETS_SCOPES } from "../src/sheets-tools";
import { SLIDES_SCOPES } from "../src/slides-tools";
import { ZOHO_BASE_SCOPES } from "../src/zoho";
import { OWNER, fake, installFake, registerGoogleArea, useHandlers } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { Jar, ORIGIN, go, send, uiLogin } from "./mcp-client";
import { ALL_SCOPES } from "./scopes";

const BASE = "https://example.test";
const vars = env as unknown as Record<string, string | undefined>;
type Form = Record<string, string>;
type Hook = (form: Form, request: Request) => unknown;
const over: Partial<Record<"google" | "ms" | "zoho" | "gmail" | "docs" | "graph" | "zohoMail" | "revoke" | "photo" | "download", Hook>> = {};
const hook = (key: keyof typeof over) => async ({ request }: { request: Request }) => {
  const f = over[key];
  if (!f) return undefined;
  const form = request.method === "POST" && /urlencoded/.test(request.headers.get("content-type") ?? "")
    ? Object.fromEntries(new URLSearchParams(await request.clone().text())) as Form : {};
  return await f(form, request) as Response | undefined;
};
registerGoogleArea(
  http.post("https://oauth.test/token", hook("google") as never),
  http.post("https://oauth.test/revoke", hook("revoke") as never),
  http.post("https://mslogin.test/common/oauth2/v2.0/token", hook("ms") as never),
  http.post("https://zohoaccounts.test/oauth/v2/token", hook("zoho") as never),
  http.all(/^https:\/\/gmail\.test\//, hook("gmail") as never),
  http.all(/^https:\/\/(gapi|chat)\.test\//, hook("docs") as never),
  http.all(/^https:\/\/graph\.test\//, hook("graph") as never),
  http.all(/^https:\/\/zohomail\.test\/api\//, hook("zohoMail") as never),
);
useHandlers(
  http.get("https://photos.test/*", hook("photo") as never),
  http.get("https://download.test/*", hook("download") as never),
);

const json = (body: object, status = 200) => HttpResponse.json(body, { status });
const refreshOnly = (f: Hook): Hook => (form, req) => (form.grant_type === "refresh_token" ? f(form, req) : undefined);
// Flags and timers, not a shared promise: workerd stops the process when one request's promise is resolved from another.
const until = async (ok: () => boolean) => { for (let i = 0; i < 1000 && !ok(); i++) await new Promise((r) => setTimeout(r, 2)); if (!ok()) throw new Error("gate not reached"); };
function gate() {
  let opened = false, arrived = false;
  return { open: () => { opened = true; }, reached: () => until(() => arrived), hold: async () => { arrived = true; await until(() => opened); } };
}
const sql = (q: string, ...args: unknown[]) => runInDurableObject(stub(), (_i, s) => s.storage.sql.exec(q, ...args).toArray() as Record<string, any>[]);
const call = (name: string, args: Record<string, unknown>) => stub().callTool(name, args, BASE);
const search = (account: string) => call("search", { account, query: "x" });
const account = async (sub: string) => (await stub().listAccounts()).find((a) => a.sub === sub);
const defaults = async () => (await stub().listAccounts()).filter((a) => a.isDefault).map((a) => a.alias);

let n = 0;
async function linkMs(id: string, email: string, refresh = `msrt-${email}`, scopes = MS_BASE_SCOPES, expectSub?: string) {
  const code = `ms-${++n}`;
  msFake.codes[code] = { id, email, scope: scopes.join(" "), refresh };
  return stub().linkMicrosoft(code, `${BASE}/microsoft/callback`, scopes, expectSub);
}
async function microsoft(email = "m@example.test", id = "id-m") {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  const r = await linkMs(id, email);
  if ("error" in r) throw new Error(r.error);
  return r.account;
}
async function linkZoho(email: string, zuid = 8200001, scopes = ZOHO_BASE_SCOPES, refresh?: string) {
  const code = `z-${++n}`;
  zohoFake.codes[code] = { zuid, email, scope: scopes.join(" "), ...(refresh ? { refresh } : {}) };
  return stub().linkZoho(code, `${BASE}/zoho/callback`, scopes, "au");
}
async function zoho(email = "z@example.test", scopes = ZOHO_BASE_SCOPES) {
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  const r = await linkZoho(email, 8200001, scopes);
  if ("error" in r) throw new Error(r.error);
  return r.account;
}

const saved = { ...vars };
beforeAll(installFake);
beforeEach(async () => {
  for (const k of Object.keys(over)) delete over[k as keyof typeof over];
  fake.reset(); msFake.reset(); zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
});
afterEach(() => {
  for (const k of ["OWNER_EMAILS", "TOKEN_KEY", "SETUP_CODE", "GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET"]) vars[k] = saved[k];
});

// The access token was revoked early (the person removed the app, changed their password, or Zoho dropped its oldest token).
describe("an access token refused before it expires", () => {
  const deadToken = () => {
    let refused = false;
    let mints = 0;
    over.google = refreshOnly(() => (++mints, refused ? json({ error: "invalid_grant" }, 400) : undefined));
    return { revoke: () => { refused = true; over.gmail = over.docs = () => json({ error: { code: 401, message: "Invalid Credentials" } }, 401); }, mints: () => mints };
  };

  it("search all: a revoked Google account is reported as needing sign-in, not as a 401 for an hour", async () => {
    const a = await seed("a@example.test");
    await seed("b@example.test");
    const g = deadToken();
    expect((await search("all")).ok).toBe(true);
    g.revoke();
    for (let i = 0; i < 3; i++) await search("all");
    expect((await account(a.sub))!.status).toBe("reauth_needed");
  });

  it("check_new_mail: a revoked account is noticed by the second look", async () => {
    const a = await seed("a@example.test");
    const g = deadToken();
    const start = JSON.parse((await call("check_new_mail", { account: "all" })).text);
    await call("check_new_mail", { account: "all", cursor: start.cursor });
    g.revoke();
    for (let i = 0; i < 3; i++) await call("check_new_mail", { account: "all", cursor: start.cursor });
    expect((await account(a.sub))!.status).toBe("reauth_needed");
  });

  it("get_document on one account: a revoked account is noticed by the second call", async () => {
    const a = await seed("a@example.test", { scopes: [...ALL_SCOPES, DOCS_SCOPES.read] });
    const g = deadToken();
    await search("a");
    g.revoke();
    const texts: string[] = [];
    for (let i = 0; i < 3; i++) texts.push((await call("get_document", { account: "a", document_id: "doc1" })).text);
    expect(texts.at(-1)).toContain("reauth_needed");
    expect((await account(a.sub))!.status).toBe("reauth_needed");
  });

  it("search all: a healthy Zoho grant whose stored token was dropped recovers on the next call", async () => {
    await zoho();
    let bad = "Zoho-oauthtoken zat-zrt-z@example.test";
    over.zoho = refreshOnly(() => { bad = ""; return undefined; });
    over.zohoMail = (_f, req) => (req.headers.get("authorization") === bad ? json({ data: { errorCode: "INVALID_OAUTHTOKEN" }, status: { code: 401 } }, 401) : undefined);
    await search("all");
    await abortAllDurableObjects();
    const second = JSON.parse((await search("all")).text);
    expect(second.errors).toEqual([]);
  });

  it("does not drop a token refused for a missing permission, nor for a refused download address", async () => {
    await zoho();
    over.zohoMail = () => json({ data: { errorCode: "INVALID_OAUTHSCOPE" }, status: { code: 401 } }, 401);
    await search("all");
    expect(await sql("SELECT sub FROM access_tokens")).toHaveLength(1);

    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await linkMs("id-m", "m@example.test", undefined, [...MS_BASE_SCOPES, "Files.Read"]);
    let mints = 0, downloads = 0;
    over.ms = refreshOnly(() => (mints++, undefined));
    over.graph = (_f, req) => (new URL(req.url).pathname.endsWith("/content")
      ? new HttpResponse(null, { status: 302, headers: { location: "https://download.test/file" } }) : json({ name: "a.pptx", file: { mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" } }));
    over.download = () => (downloads++, new HttpResponse(null, { status: 401 }));
    for (let i = 0; i < 2; i++) expect((await call("export_presentation", { account: "m", presentation_id: "p1", format: "original" })).ok).toBe(false);
    expect({ mints, downloads }).toEqual({ mints: 1, downloads: 2 });
  });

  it("Zoho reporting a refused token with HTTP 200 also drops it", async () => {
    await zoho();
    let bad = true;
    over.zohoMail = () => (bad ? json({ data: { errorCode: "INVALID_OAUTHTOKEN" }, status: { code: 200 } }) : undefined);
    await search("all");
    expect(await sql("SELECT sub FROM access_tokens")).toEqual([]);
    bad = false;
    expect(JSON.parse((await search("all")).text).errors).toEqual([]);
  });

  // The grant is healthy here: one new token would fix every one of these.
  it.each([
    ["get_document", { document_id: "doc1" }],
    ["get_workbook", { workbook_id: "wb1" }],
    ["get_presentation", { presentation_id: "p1" }],
    ["list_chat_spaces", {}],
    ["list_calendars", {}],
  ])("%s (Google) asks for a new token after a refused one", async (name, args) => {
    const s = await stub().upsertAccount({ sub: "g", email: "a@example.test", refreshToken: "rt-a@example.test", chatEligible: true,
      scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read, DOCS_SCOPES.read, SHEETS_SCOPES.read, SLIDES_SCOPES.read, CHAT_SCOPES.spaces] });
    let mints = 0;
    over.google = refreshOnly(() => (mints++, undefined));
    over.docs = () => json({ error: { code: 401, message: "Invalid Credentials" } }, 401);
    for (let i = 0; i < 3; i++) await call(name, { account: s.alias, ...args });
    expect(mints).toBeGreaterThan(1);
  });

  it("get_document (Microsoft) asks for a new token after a refused one", async () => {
    await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
    await linkMs("id-m", "m@example.test", undefined, [...MS_BASE_SCOPES, "Files.Read"]);
    let mints = 0;
    over.ms = refreshOnly(() => (mints++, undefined));
    over.graph = () => json({ error: { code: "InvalidAuthenticationToken" } }, 401);
    for (let i = 0; i < 3; i++) await call("get_document", { account: "m", document_id: "d1" });
    expect(mints).toBeGreaterThan(1);
  });

  it("Zoho: searches that stay refused do not use up its 10 new tokens in 10 minutes", async () => {
    await zoho();
    let mints = 0;
    over.zoho = refreshOnly(() => (mints++, undefined));
    over.zohoMail = () => json({ data: { errorCode: "INVALID_OAUTHTOKEN" }, status: { code: 401 } }, 401);
    for (let i = 0; i < 5; i++) expect((await search("z")).ok).toBe(false);
    expect(mints).toBe(1);
  });

  it("keeps a token refused straight after it replaced a refused one, for two minutes", async () => {
    let mints = 0;
    let now = Date.now();
    const clock = vi.spyOn(Date, "now").mockImplementation(() => now);
    try {
      const cache = new TokenCache(env as unknown as Env, async () => "rt", { issue: async () => ({ access_token: `at${++mints}`, expires_in: 3600 }) });
      const refused = async (rejected?: Awaited<ReturnType<TokenCache["get"]>>) => {
        const token = await cache.get(rejected);
        cache.reject(token.token);
        return token;
      };
      await refused(await refused());
      expect(mints).toBe(2);
      now += 119_000;
      expect((await refused(await refused())).token).toBe("at2");
      now += 2_000;
      expect((await refused(await refused())).token).toBe("at3");
      expect(mints).toBe(3);
    } finally {
      clock.mockRestore();
    }
  });

  it("two calls refused one after the other for the same old token cost one refresh", async () => {
    let mints = 0;
    const cache = new TokenCache(env as unknown as Env, async () => "rt", { issue: async () => ({ access_token: `at${++mints}`, expires_in: 3600 }) });
    const old = await cache.get();
    expect((await cache.get(old)).token).toBe("at2");
    // The second call was refused for the same old token, but its refusal arrived after the refresh above had finished.
    expect((await cache.get(old)).token).toBe("at2");
    expect(mints).toBe(2);
  });
});

describe("linking again while an older call is still refreshing", () => {
  it("Google: a late invalid_grant for the old grant does not disable the new one", async () => {
    const a = await seed("a@example.test");
    const g = gate();
    over.google = refreshOnly(async (f) => { if (f.refresh_token !== "rt-a@example.test") return undefined; await g.hold(); return json({ error: "invalid_grant" }, 400); });
    const old = search("a");
    await g.reached();
    const again = await stub().upsertAccount({ sub: a.sub, email: a.email, refreshToken: "rt-new", scopes: ALL_SCOPES });
    expect(again.status).toBe("ok");
    g.open();
    await old;
    expect((await account(a.sub))!.status).toBe("ok");
  });

  it("Microsoft: a late invalid_grant for the old grant does not disable the new one", async () => {
    const a = await microsoft();
    const g = gate();
    over.ms = refreshOnly(async (f) => { if (f.refresh_token !== "msrt-m@example.test") return undefined; await g.hold(); return json({ error: "invalid_grant" }, 400); });
    const old = stub().checkAccount(a.sub);
    await g.reached();
    expect(await linkMs("id-m", "m@example.test", "msrt-new")).toMatchObject({ account: { status: "ok" } });
    g.open();
    await old;
    expect((await account(a.sub))!.status).toBe("ok");
  });

  it("Microsoft: a late rotated token from the old grant does not replace the new grant", async () => {
    const a = await microsoft();
    const g = gate();
    const used: string[] = [];
    over.ms = refreshOnly(async (f) => {
      used.push(f.refresh_token);
      if (f.refresh_token === "msrt-m@example.test") { await g.hold(); return json({ access_token: "msat-msrt-m@example.test", expires_in: 3600, refresh_token: "msrt-old~1" }); }
      return json({ access_token: "msat-msrt-m@example.test", expires_in: 3600 });
    });
    const old = search("m");
    await g.reached();
    await linkMs("id-m", "m@example.test", "msrt-new");
    g.open();
    await old;
    await abortAllDurableObjects();
    await stub().checkAccount(a.sub);
    expect(used.at(-1)).toBe("msrt-new");
  });

  it("Zoho: a late refusal for a missing permission does not take it off the new link", async () => {
    const a = await zoho();
    const before = (await account(a.sub))!.scopes;
    const g = gate();
    over.zohoMail = async (_f, req) => {
      if (!req.url.includes("/messages/")) return undefined;
      await g.hold();
      return json({ data: { errorCode: "INVALID_OAUTHSCOPE" }, status: { code: 401 } }, 401);
    };
    const old = search("z");
    await g.reached();
    expect(await linkZoho("z@example.test")).toMatchObject({ account: { sub: a.sub } });
    g.open();
    expect((await old).ok).toBe(false);
    expect(await account(a.sub)).toMatchObject({ status: "ok", scopes: before });
  });

  it("Zoho: a late access token from the old grant does not replace the new grant's token", async () => {
    const a = await zoho();
    await sql("UPDATE access_tokens SET expires = 0");
    await abortAllDurableObjects();
    const g = gate();
    over.zoho = refreshOnly(async () => { await g.hold(); return json({ access_token: "zat-OLD", expires_in: 3600 }); });
    const seen: string[] = [];
    over.zohoMail = (_f, req) => { seen.push(req.headers.get("authorization")!); return undefined; };
    const old = search("z");
    await g.reached();
    expect(await linkZoho("z@example.test")).toMatchObject({ account: { sub: a.sub } });
    g.open();
    await old;
    await abortAllDurableObjects();
    seen.length = 0;
    await search("z");
    expect(seen[0]).toBe("Zoho-oauthtoken zat-zrt-z@example.test");
  });
});

describe("access withdrawn while a call waits for its token", () => {
  const draftOf = {
    google: async () => "r1",
    microsoft: async () => {
      msFake.mailboxes["m@example.test"] = [msMessage({ id: "d9", conv: "c9", from: "m@example.test", to: "bob@example.test", subject: "Hi", body: "x", folder: "drafts", isDraft: true })];
      return "d9";
    },
    zoho: async () => JSON.parse((await call("create_draft", { account: "z", to: ["bob@example.test"], subject: "Hi", body: "x" })).text).draft_id as string,
  };
  const link = { google: () => seed("a@example.test"), microsoft: () => microsoft(), zoho: () => zoho() };
  const hooks = { google: ["google", "gmail"], microsoft: ["ms", "graph"], zoho: ["zoho", "zohoMail"] } as const;

  it.each((["google", "microsoft", "zoho"] as const).flatMap((p) => [[p, "removed"], [p, "switched off"]] as const))("%s: nothing is sent once the account is %s", async (provider, what) => {
    const a = await link[provider]();
    await stub().setSwitch(a.sub, { group: "send" }, true);
    const draft_id = await draftOf[provider]();
    await sql("UPDATE access_tokens SET expires = 0");
    await abortAllDurableObjects();
    const g = gate();
    const [token, api] = hooks[provider];
    over[token] = refreshOnly(async () => { await g.hold(); return undefined; });
    let requests = 0;
    over[api] = () => (requests++, undefined);
    const sending = call("send_draft", { account: a.alias, draft_id });
    await g.reached();
    if (what === "removed") await stub().removeAccount(a.sub);
    else await stub().setSwitch(a.sub, { group: "send" }, false);
    g.open();
    expect(await sending).toEqual({ ok: false, text: what === "removed" ? "Account was removed" : expect.stringMatching(/^Refused for .: send_draft is switched off for this account/) });
    expect(requests).toBe(0);
  });

  it("stops a read as well", async () => {
    const a = await seed("a@example.test");
    const g = gate();
    over.google = refreshOnly(async () => { await g.hold(); return undefined; });
    const reading = search("a");
    await g.reached();
    await stub().setSwitch(a.sub, { tool: "search" }, false);
    g.open();
    expect((await reading).text).toMatch(/search is switched off for this account/);
    expect(fake.calls.filter((c) => c.kind === "gmail")).toEqual([]);
  });
});

describe("refresh failures", () => {
  it("a Google token endpoint 5xx is temporary and says so", async () => {
    const a = await seed("a@example.test");
    fake.tokenFailures = 2;
    expect((await search("a")).text).toMatch(/token_error.*Try again/);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok", error: expect.stringMatching(/token_error.*Try again/) });
    expect((await search("a")).ok).toBe(true);
  });

  it("an app whose secret was replaced is named as the cause, without the provider's description", async () => {
    const a = await seed("a@example.test");
    over.google = refreshOnly(() => json({ error: "invalid_client", error_description: "PRIVATE detail" }, 401));
    const text = "Google token endpoint refused the request (invalid_client). Check the Google client ID and secret.";
    expect(await search("a")).toEqual({ ok: false, text });
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok", error: text });

    const m = await microsoft();
    over.ms = refreshOnly(() => json({ error: "invalid_client" }, 401));
    expect(await stub().checkAccount(m.sub)).toEqual({ status: "ok", error: expect.stringMatching(/^Microsoft refused the app secret \(invalid_client\)/) });
  });
});

describe("removing accounts", () => {
  it("removing the default and another account at once leaves exactly one default", async () => {
    const a = await seed("a@example.test"), b = await seed("b@example.test");
    await seed("c@example.test");
    const g = gate();
    over.revoke = async (f) => { if (f.token === "rt-b@example.test") await g.hold(); return json({}); };
    const slow = stub().removeAccount(b.sub);
    await g.reached();
    await stub().removeAccount(a.sub);
    g.open();
    await slow;
    expect(await defaults()).toEqual(["c"]);
  });

  it("choosing a new default while the old one is being removed leaves only the chosen default", async () => {
    const old = await seed("old@example.test");
    await seed("aunt@example.test");
    const work = await seed("work@example.test");
    const g = gate();
    over.revoke = async () => { await g.hold(); return json({}); };
    const removing = stub().removeAccount(old.sub);
    await g.reached();
    expect(await stub().setDefault(work.sub)).toEqual({ ok: true });
    g.open();
    await removing;
    expect({ defaults: await defaults(), used: JSON.parse((await search("default")).text).account }).toEqual({ defaults: ["work"], used: "work" });
  });

  it("an account linked again while its removal waits on the provider is kept", async () => {
    const a = await seed("a@example.test");
    const g = gate();
    over.revoke = async () => { await g.hold(); return json({}); };
    const removing = stub().removeAccount(a.sub);
    await g.reached();
    await stub().upsertAccount({ sub: a.sub, email: a.email, refreshToken: "rt-new", scopes: ALL_SCOPES });
    g.open();
    await removing;
    expect(await account(a.sub)).toMatchObject({ status: "ok" });
  });

  it("does not run new tool calls on an account whose removal has started", async () => {
    const a = await seed("a@example.test");
    await seed("b@example.test");
    const g = gate();
    over.revoke = async () => { await g.hold(); return json({}); };
    const removing = stub().removeAccount(a.sub);
    await g.reached();
    const during = await call("create_draft", { account: "a", to: ["x@example.test"], subject: "s", body: "b" });
    g.open();
    await removing;
    expect(during.ok).toBe(false);
  });

  it("making the departing account the default does not leave the server with none", async () => {
    await seed("work@example.test");
    const going = await seed("going@example.test");
    const g = gate();
    over.revoke = async () => { await g.hold(); return json({}); };
    const removing = stub().removeAccount(going.sub);
    await g.reached();
    expect(await stub().setDefault(going.sub)).toEqual({ error: "No such account" });
    g.open();
    expect(await removing).toEqual({ revoked: true });
    expect(await defaults()).toEqual(["work"]);
  });

  it("a picture that arrives after removal is not stored", async () => {
    const a = await stub().upsertAccount({ sub: "p", email: "p@example.test", refreshToken: "rt-p", scopes: ALL_SCOPES, photoUrl: "https://photos.test/x=s96-c" });
    const g = gate();
    over.photo = async () => { await g.hold(); return new HttpResponse(new Uint8Array(3), { headers: { "content-type": "image/png" } }); };
    const photo = stub().accountPhoto(a.sub).then(() => {}, () => {});
    await g.reached();
    await stub().removeAccount(a.sub);
    g.open();
    await photo;
    expect(await sql("SELECT sub FROM photos")).toEqual([]);
  });
});

describe("permission links for an account that has gone", () => {
  it("does not add a Google account back", async () => {
    const jar = (await uiLogin(OWNER)).jar;
    const start = async (q = "") => new URL((await go(jar, `/google/start${q}`)).headers.get("location")!).searchParams.get("state")!;
    const finish = async (code: string, state: string) => (await go(jar, `/google/callback?code=${code}&state=${encodeURIComponent(state)}`)).headers.get("location");
    for (const code of ["c1", "c2"]) fake.codes[code] = { sub: "s1", email: "a@example.test", scope: ["openid", "email", ...ALL_SCOPES].join(" "), refresh: "rt-a@example.test" };
    expect(await finish("c1", await start())).toBe("/?linked=a");
    const state = await start("?account=s1&services=calendar");
    await stub().removeAccount("s1");
    expect(await finish("c2", state)).toBe("/?link_error=account_not_found");
    expect(await stub().listAccounts()).toEqual([]);
  });

  it("does not add a Microsoft or Zoho account back", async () => {
    const m = await microsoft();
    const z = await zoho();
    await stub().removeAccount(m.sub);
    await stub().removeAccount(z.sub);
    expect(await linkMs("id-m", m.email, undefined, MS_BASE_SCOPES, m.sub)).toEqual({ error: "account_not_found" });
    zohoFake.codes.gone = { zuid: 8200001, email: z.email, scope: ZOHO_BASE_SCOPES.join(" ") };
    expect(await stub().linkZoho("gone", `${BASE}/zoho/callback`, ZOHO_BASE_SCOPES, "au", z.sub)).toEqual({ error: "account_not_found" });
    expect(await stub().listAccounts()).toEqual([]);
    expect(await sql("SELECT sub FROM access_tokens")).toEqual([]);
  });
});

describe("a changed or bad TOKEN_KEY", () => {
  const OTHER = "IB8eHRwbGhkYFxYVFBMSERAPDg0MCwoJCAcGBQQDAgE=";
  const UNREADABLE = /saved sign-in cannot be read with the current TOKEN_KEY.*Restore the previous key, or add the account again/;
  const change = async (key: string | undefined) => { vars.TOKEN_KEY = key; await abortAllDurableObjects(); };
  const status = async (args = {}) => JSON.parse((await call("postie_status", args)).text);

  it("tools, Check and every status say the saved sign-in cannot be read, and the old key brings it back", async () => {
    const a = await seed("a@example.test");
    const old = vars.TOKEN_KEY;
    await change(OTHER);
    expect(await account(a.sub)).toMatchObject({ status: "unreadable" });
    expect(await search("a")).toEqual({ ok: false, text: expect.stringMatching(UNREADABLE) });
    expect((await call("check_new_mail", { account: "all" })).text).toMatch(UNREADABLE);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "unreadable", error: expect.stringMatching(UNREADABLE) });
    expect(JSON.parse((await call("list_accounts", {})).text).accounts).toEqual([expect.objectContaining({ status: "unreadable", problem: expect.stringMatching(UNREADABLE) })]);
    const report = await status({ area: "mail" });
    expect(report.providers[0]).toMatchObject({ provider: "google", state: "unreadable" });
    expect(report.areas[0].accounts[0]).toMatchObject({ state: "unreadable" });
    expect(report.actions.unreadable).toMatch(UNREADABLE);
    expect(fake.calls).toEqual([]);

    await change(old);
    expect(await account(a.sub)).toMatchObject({ status: "ok" });
    expect((await search("a")).ok).toBe(true);
  });

  it("linking again under the new key restores the account with its alias and switches", async () => {
    const a = await seed("a@example.test");
    await stub().setAlias(a.sub, "desk");
    await stub().setSwitch(a.sub, { group: "draft" }, false);
    await change(OTHER);
    expect(await seed("a@example.test")).toMatchObject({ alias: "desk", status: "ok", groups: { draft: false } });
    expect((await search("desk")).ok).toBe(true);
  });

  it.each(["c2hvcnQ=", "not base64!"])("a TOKEN_KEY that is not 32 bytes (%s) gets the setup page, naming the secret only", async (key) => {
    vars.TOKEN_KEY = key;
    const res = await send("/login");
    const text = await res.text();
    expect({ status: res.status, named: text.includes("TOKEN_KEY"), shown: text.includes(key) }).toEqual({ status: 503, named: true, shown: false });
  });
});

describe("changing the stored setup", () => {
  it("refuses an owner list that leaves out the signed-in owner", async () => {
    for (const k of ["OWNER_EMAILS", "TOKEN_KEY", "GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET"]) delete vars[k];
    vars.SETUP_CODE = "correct-horse-battery";
    const { forgetWorkerConfig } = await import("../src/setup");
    forgetWorkerConfig();
    const save = (jar: Jar, ownerEmail: string) => go(jar, "/api/setup", { method: "POST", headers: { origin: ORIGIN, "content-type": "application/json" },
      body: JSON.stringify({ code: "correct-horse-battery", ownerEmail, clientId: "123456789-sample.apps.googleusercontent.com", clientSecret: "fake-secret-value" }) });
    try {
      expect((await save(new Jar(), OWNER)).status).toBe(200);
      vars.GOOGLE_CLIENT_ID = saved.GOOGLE_CLIENT_ID; // The fake issues identities to this client.
      const { jar } = await uiLogin(OWNER);
      const typo = await save(jar, "ownr@example.test");
      expect({ status: typo.status, body: await typo.json() }).toEqual({ status: 400, body: { error: "owner_not_listed" } });
      expect((await go(jar, "/api/state")).status).toBe(200);
      expect((await save(jar, `second@example.test, ${OWNER}`)).status).toBe(200);
      expect((await go(jar, "/api/state")).status).toBe(200);
    } finally {
      forgetWorkerConfig();
    }
  });
});

describe("selectors and switches", () => {
  it('postie_status accepts account "default", among visible accounts only', async () => {
    const a = await seed("a@example.test");
    await seed("b@example.test");
    const report = async () => JSON.parse((await call("postie_status", { account: "Default" })).text);
    expect((await report()).providers).toEqual([{ provider: "google", state: "linked", accounts: ["a"] }]);
    await stub().setSwitch(a.sub, { tool: "list_accounts" }, false);
    expect(await report()).toMatchObject({ connected: false, providers: [] });
  });

  it.each(["constructor", "__proto__", "toString"])("a switch group named %s is refused", async (group) => {
    const a = await seed("a@example.test");
    const { jar } = await uiLogin(OWNER);
    const res = await go(jar, `/api/accounts/${a.sub}/switch`, { method: "POST", headers: { origin: ORIGIN, "content-type": "application/json" }, body: `{"group":"${group}","on":true}` });
    expect(res.status).toBe(400);
    expect(await account(a.sub)).toEqual(a);
  });
});
