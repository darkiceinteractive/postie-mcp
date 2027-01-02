import { abortAllDurableObjects, reset } from "cloudflare:test";
import { HttpResponse, http } from "msw";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { CALENDAR_SCOPES, ZOHO_CALENDAR_SCOPES } from "../src/calendar-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { SCOPES } from "../src/tools";
import { ZOHO_BASE_SCOPES } from "../src/zoho";
import { fake, installFake, registerGoogleArea } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { ALL_SCOPES } from "./scopes";

const BASE = "https://example.test";
const EVENTS = { calendar_id: "primary", start: "2026-12-15T00:00:00Z", end: "2026-12-16T00:00:00Z" };
type Reply = { status: number; body: unknown } | "network";

// Set per test; an unset one falls through to the shared fakes.
const over: Partial<Record<"token" | "msToken" | "zohoToken" | "calendar" | "gmail" | "graph" | "zohoMail" | "zohoCalendar", Reply>> = {};
const hits: string[] = [];
const answer = (key: keyof typeof over) => () => {
  const reply = over[key];
  if (!reply) return undefined;
  hits.push(key);
  return reply === "network" ? HttpResponse.error() : HttpResponse.json(reply.body as object, { status: reply.status });
};
registerGoogleArea(
  http.post("https://oauth.test/token", answer("token")),
  http.post("https://mslogin.test/common/oauth2/v2.0/token", answer("msToken")),
  http.post("https://zohoaccounts.test/oauth/v2/token", answer("zohoToken")),
  http.all(/^https:\/\/gapi\.test\/calendar\//, answer("calendar")),
  http.all(/^https:\/\/gmail\.test\//, answer("gmail")),
  http.all(/^https:\/\/graph\.test\//, answer("graph")),
  http.all(/^https:\/\/zohomail\.test\/api\//, answer("zohoMail")),
  http.all(/^https:\/\/calendar\.zoho\.com\.au\//, answer("zohoCalendar")),
);

const googleRefusal = (reason: string, message: string): Reply => ({ status: 403, body: { error: { code: 403, message, status: "PERMISSION_DENIED", errors: [{ reason, message }] } } });
const SCOPE_REFUSAL = googleRefusal("insufficientPermissions", "Request had insufficient authentication scopes.");
const graphRefusal = (code: string, message: string): Reply => ({ status: 403, body: { error: { code, message } } });
const googleToken = (scopes: string[]): Reply => ({ status: 200, body: { access_token: "at-rt-a@example.test", expires_in: 3600, scope: scopes.join(" ") } });
const msToken = (scopes: string[]): Reply => ({ status: 200, body: { access_token: "msat-msrt-m@example.test", expires_in: 3600, scope: scopes.map((s) => `https://graph.microsoft.com/${s}`).join(" ") } });

const call = (name: string, args: Record<string, unknown>) => stub().callTool(name, args, BASE);
const account = async (alias: string) => (await stub().listAccounts()).find((a) => a.alias === alias)!;
const status = async (alias: string) => (await account(alias)).status;
const areaState = async (alias: string, area: string) => {
  const report = JSON.parse((await call("postie_status", { account: alias, area })).text);
  return report.areas[0].accounts[0].state as string;
};

const google = () => seed("a@example.test", { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] });
async function microsoft() {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  return stub().upsertAccount({ sub: "ms:id-m", email: "m@example.test", refreshToken: "msrt-m@example.test", scopes: [...MS_BASE_SCOPES, "Calendars.Read"], provider: "microsoft" });
}
async function zoho(scopes = ZOHO_BASE_SCOPES) {
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  zohoFake.codes.z = { zuid: 8200001, email: "z@example.test", scope: scopes.join(" ") };
  const out = await stub().linkZoho("z", `${BASE}/zoho/callback`, scopes, "au");
  if ("error" in out) throw new Error(out.error);
  return out.account;
}

beforeAll(installFake);
beforeEach(async () => {
  hits.length = 0;
  for (const key of Object.keys(over)) delete over[key as keyof typeof over];
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
});

describe("a dead grant asks for a new sign-in", () => {
  it("Google invalid_grant", async () => {
    const a = await google();
    over.token = { status: 400, body: { error: "invalid_grant", error_description: "Token has been expired or revoked." } };
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "reauth_needed" });
    expect(await areaState("a", "mail")).toBe("sign_in");
  });

  it.each([
    ["invalid_grant", { error: "invalid_grant", error_description: "AADSTS70008: expired" }],
    ["AADSTS50173 in error_codes", { error: "invalid_request", error_codes: [50173], error_description: "The provided grant has expired due to it being revoked" }],
    ["AADSTS50173 in the description", { error: "server_error", error_description: "AADSTS50173: The provided grant has expired due to it being revoked" }],
    ["consent_required", { error: "consent_required", error_description: "AADSTS65001: no consent" }],
    ["interaction_required", { error: "interaction_required", error_description: "AADSTS50076: more is needed" }],
  ])("Microsoft %s", async (_name, body) => {
    const m = await microsoft();
    over.msToken = { status: 400, body };
    expect(await stub().checkAccount(m.sub)).toEqual({ status: "reauth_needed" });
    expect(await areaState("m", "mail")).toBe("sign_in");
  });

  it("Zoho invalid_code, which it sends with HTTP 200", async () => {
    const z = await zoho();
    await abortAllDurableObjects();
    over.zohoMail = { status: 401, body: { data: { errorCode: "INVALID_OAUTHTOKEN" }, status: { code: 401 } } };
    over.zohoToken = { status: 200, body: { error: "invalid_code" } };
    expect(await stub().checkAccount(z.sub)).toEqual({ status: "reauth_needed" });
  });
});

describe("a missing permission asks for that permission only", () => {
  it("Google: a refused calendar call leaves mail working and the grant linked", async () => {
    await google();
    over.token = googleToken(ALL_SCOPES);
    over.calendar = SCOPE_REFUSAL;
    const refused = await call("list_events", { account: "a", ...EVENTS });
    expect(refused).toMatchObject({ ok: false, text: expect.stringContaining("needs_scopes") });
    expect(refused.text).not.toContain("reauth_needed");
    expect(await areaState("a", "calendar")).toBe("permission");
    expect(await areaState("a", "mail")).toBe("ready");
    expect(await account("a")).toMatchObject({ status: "ok", scopes: ALL_SCOPES, services: { calendar: false } });
    expect((await call("search", { account: "a", query: "x" })).ok).toBe(true);
    // The gate now answers, so Google is not asked again.
    delete over.calendar;
    expect((await call("list_events", { account: "a", ...EVENTS })).text).toContain("needs_scopes");
    expect(fake.calls.filter((c) => c.kind === "calendar")).toHaveLength(0);
  });

  it("Google: a refused mail call sets needs_scopes, from a tool, a check and a poll", async () => {
    for (const via of ["tool", "check", "poll"] as const) {
      const a = await google();
      const start = (await stub().pollEvents({ name: "email.received", arguments: {}, cursor: null })) as { result: { cursor: string } };
      over.gmail = SCOPE_REFUSAL;
      if (via === "tool") expect((await call("search", { account: "a", query: "x" })).text).toContain("needs_scopes");
      if (via === "check") expect(await stub().checkAccount(a.sub)).toEqual({ status: "needs_scopes" });
      if (via === "poll") await stub().pollEvents({ name: "email.received", arguments: {}, cursor: start.result.cursor });
      expect(await status("a"), via).toBe("needs_scopes");
      expect(await areaState("a", "mail"), via).toBe("permission");
      delete over.gmail;
      // Linking again with the permission restores the account.
      expect((await google()).status).toBe("ok");
      expect((await call("search", { account: "a", query: "x" })).ok, via).toBe(true);
      await reset();
      await abortAllDurableObjects();
    }
  });

  // The refusal is then about something else, and linking again would not cure it.
  it("Google: keeps the area when the token does carry the permission", async () => {
    const a = await google();
    over.token = googleToken([...ALL_SCOPES, CALENDAR_SCOPES.read]);
    over.calendar = SCOPE_REFUSAL;
    expect((await call("list_events", { account: "a", ...EVENTS })).ok).toBe(false);
    expect(hits).toContain("calendar");
    expect(await account("a")).toEqual(a);
  });

  it("Microsoft: access denied, when the token does not carry the permission", async () => {
    await microsoft();
    over.msToken = msToken(MS_BASE_SCOPES);
    over.graph = graphRefusal("ErrorAccessDenied", "Access is denied. Check credentials and try again.");
    const refused = await call("list_events", { account: "m", ...EVENTS });
    expect(refused).toMatchObject({ ok: false, text: expect.stringContaining("needs_scopes") });
    expect(await areaState("m", "calendar")).toBe("permission");
    expect(await areaState("m", "mail")).toBe("ready");
    expect(await status("m")).toBe("ok");
  });

  it("Microsoft: access denied to one item, when the token does carry the permission", async () => {
    const m = await microsoft();
    over.msToken = msToken([...MS_BASE_SCOPES, "Calendars.Read"]);
    over.graph = graphRefusal("ErrorAccessDenied", "Access is denied. Check credentials and try again.");
    expect((await call("list_events", { account: "m", ...EVENTS })).ok).toBe(false);
    expect(hits).toContain("graph");
    expect(await account("m")).toEqual(m);
  });

  it.each([
    ["a token reply without a scope list", {}],
    ["a token reply that lacks the permission", { scope: ZOHO_BASE_SCOPES.filter((s) => s !== "ZohoMail.messages.READ").join(" ") }],
  ])("Zoho: an invalid scope answer, with %s", async (_name, extra) => {
    const z = await zoho();
    over.zohoToken = { status: 200, body: { access_token: "zat-new", expires_in: 3600, ...extra } };
    over.zohoMail = { status: 401, body: { data: { errorCode: "INVALID_OAUTHSCOPE" }, status: { code: 401 } } };
    expect((await call("search", { account: z.alias, query: "x" })).text).toContain("needs_scopes");
    expect(await status(z.alias)).toBe("needs_scopes");
  });
});

describe("a refused call whose token reply has no scope list", () => {
  const { calendar, events } = ZOHO_CALENDAR_SCOPES;
  const window = { start: EVENTS.start, end: EVENTS.end };
  const link = async () => {
    const z = await zoho([...ZOHO_BASE_SCOPES, calendar, events]);
    over.zohoToken = { status: 200, body: { access_token: "zat-new", expires_in: 3600 } };
    over.zohoCalendar = { status: 401, body: { error: [{ message: "OAUTH_SCOPE_MISMATCH" }] } };
    return z;
  };

  it("keeps the tool's own scope when the call also relied on another one", async () => {
    const z = await link();
    const refused = await call("list_events", { account: z.alias, ...window });
    expect(refused).toMatchObject({ ok: false, text: expect.stringContaining("needs_scopes") });
    expect((await account(z.alias)).scopes).toContain(events);
    expect((await account(z.alias)).scopes).not.toContain(calendar);
  });

  it("takes the tool's own scope off when the call relied on nothing else", async () => {
    const z = await link();
    expect((await call("list_events", { account: z.alias, calendar_id: "c1", ...window })).text).toContain("needs_scopes");
    expect((await account(z.alias)).scopes).not.toContain(events);
    expect((await account(z.alias)).scopes).toContain(calendar);
  });
});

describe("a grant that dies between the refused call and the look at its scopes", () => {
  let dying = false;
  const die = () => {
    if (dying) over.token = { status: 400, body: { error: "invalid_grant" } };
    return undefined;
  };

  it.each(["tool", "check", "poll"] as const)("asks for a new sign-in, from a %s", async (via) => {
    registerGoogleArea(http.all(/^https:\/\/gapi\.test\/calendar\//, die), http.all(/^https:\/\/gmail\.test\//, die));
    const a = await google();
    const start = (await stub().pollEvents({ name: "email.received", arguments: {}, cursor: null })) as { result: { cursor: string } };
    // Too short to be reused, so the look at the scopes asks for a token again.
    over.token = { status: 200, body: { access_token: "at-rt-a@example.test", expires_in: 30, scope: ALL_SCOPES.join(" ") } };
    over.calendar = SCOPE_REFUSAL;
    over.gmail = SCOPE_REFUSAL;
    dying = true;
    try {
      if (via === "tool") expect((await call("list_events", { account: "a", ...EVENTS })).text).toContain("reauth_needed");
      if (via === "check") expect(await stub().checkAccount(a.sub)).toEqual({ status: "reauth_needed" });
      if (via === "poll") {
        const r = await stub().pollEvents({ name: "email.received", arguments: {}, cursor: start.result.cursor });
        expect(r).toMatchObject({ result: { errors: [{ account: "a", error: expect.stringContaining("reauth_needed") }] } });
      }
    } finally {
      dying = false;
    }
    expect(await account("a")).toMatchObject({ status: "reauth_needed", scopes: a.scopes });
  });
});

describe("other failures change no state", () => {
  it.each([
    ["a rate limit", googleRefusal("rateLimitExceeded", "Rate Limit Exceeded")],
    ["an API that is switched off", googleRefusal("accessNotConfigured", "Calendar API has not been used in project 1")],
    ["a file permission", googleRefusal("insufficientFilePermissions", "The user does not have sufficient permissions for this file.")],
    ["a server error", { status: 503, body: { error: { message: "backend error" } } }],
    ["a network error", "network"],
  ] as [string, Reply][])("Google: %s", async (_name, reply) => {
    const a = await google();
    over.token = googleToken(ALL_SCOPES);
    over.calendar = reply;
    expect((await call("list_events", { account: "a", ...EVENTS })).ok).toBe(false);
    expect(hits).toContain("calendar");
    expect(await account("a")).toEqual(a);
  });

  it.each([
    ["503", { status: 503, body: { error: "temporarily_unavailable" } }],
    ["a network error", "network"],
  ] as [string, Reply][])("token endpoint: %s", async (_name, reply) => {
    const a = await google();
    const m = await microsoft();
    const z = await zoho();
    await abortAllDurableObjects();
    Object.assign(over, { token: reply, msToken: reply, zohoToken: reply, zohoMail: { status: 401, body: { data: { errorCode: "INVALID_OAUTHTOKEN" }, status: { code: 401 } } } });
    for (const x of [a, m, z]) {
      expect(await stub().checkAccount(x.sub), x.alias).toMatchObject({ status: "ok", error: expect.any(String) });
      expect(await account(x.alias)).toMatchObject({ status: "ok", scopes: x.scopes });
    }
    expect(new Set(hits)).toEqual(new Set(["token", "msToken", "zohoToken", "zohoMail"]));
  });

  it("does not undo a new link that lands while the refused call is in flight", async () => {
    await google();
    over.token = googleToken(ALL_SCOPES);
    let relinked = false;
    registerGoogleArea(http.all(/^https:\/\/gapi\.test\/calendar\//, async () => {
      if (relinked || over.calendar !== SCOPE_REFUSAL) return undefined;
      relinked = true;
      await seed("a@example.test", { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read, CALENDAR_SCOPES.events] });
      return undefined;
    }));
    over.calendar = SCOPE_REFUSAL;
    await call("list_events", { account: "a", ...EVENTS });
    expect(relinked).toBe(true);
    expect((await account("a")).scopes).toContain(CALENDAR_SCOPES.events);
    expect((await account("a")).scopes).toContain(SCOPES.modify);
  });
});
