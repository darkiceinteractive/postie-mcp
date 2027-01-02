// find_free_time over several accounts: the time free in all of them, worked out on the server, and what it says about an account it could not check.
import { abortAllDurableObjects, reset } from "cloudflare:test";
import { env } from "cloudflare:workers";
import { afterEach, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, installFake, type FakeCalendarEvent } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msEvent, msFake } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { ALL_SCOPES } from "./scopes";
import { CALENDAR_SCOPES, MS_CALENDAR_SCOPES } from "../src/calendar-tools";
import { MS_BASE_SCOPES } from "../src/microsoft";
import { ZOHO_BASE_SCOPES } from "../src/zoho";

const BASE = "https://example.com";
const G = "g@example.test";
const M = "m@contoso.test";
const Z = "z@zoho.test";
const DAY = { start: "2026-12-15T08:00:00+10:00", end: "2026-12-15T18:00:00+10:00", duration_minutes: 60 };

const call = async (args: Record<string, unknown>) => {
  const r = await stub().callTool("find_free_time", args, BASE);
  return { ok: r.ok, text: r.text, json: r.ok ? JSON.parse(r.text) : null };
};

// Every request made, token refreshes included, and the host a test makes fail.
let hosts: string[] = [];
let down: RegExp | null = null;
const HOSTS = { g: /^(gapi|oauth)\.test$/, m: /^(graph|mslogin)\.test$/, z: /zoho/ };
const requestsTo = (account: keyof typeof HOSTS) => hosts.filter((h) => HOSTS[account].test(h)).length;

beforeAll(() => {
  installFake();
  const inner = globalThis.fetch;
  globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const { hostname } = new URL(new Request(input, init).url);
    hosts.push(hostname);
    return down?.test(hostname) ? Response.json({ error: { message: "backend error" } }, { status: 500 }) : inner(input as RequestInfo, init);
  };
});
beforeEach(async () => {
  down = null;
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
});

const gEvent = (id: string, start: string, end: string): FakeCalendarEvent => ({ id, status: "confirmed", summary: id, start: { dateTime: start }, end: { dateTime: end } });
const busy = (startTime: string, endTime: string) => ({ startTime, endTime, fbtype: "busy" });

async function google(events: FakeCalendarEvent[] = [], email = G) {
  fake.calendars[email] = [{ id: email, summary: "Main", primary: true, accessRole: "owner", timeZone: "America/New_York", events }];
  return (await seed(email, { scopes: [...ALL_SCOPES, CALENDAR_SCOPES.read] })).sub;
}

async function microsoft(events: ReturnType<typeof msEvent>[] = [], email = M) {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  msFake.events[email] = events;
  return (await stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes: [...MS_BASE_SCOPES, MS_CALENDAR_SCOPES.read], provider: "microsoft" })).sub;
}

async function zoho(times: ReturnType<typeof busy>[] = []) {
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
  zohoFake.codes["zc"] = { zuid: 8800001, email: Z, scope: [...ZOHO_BASE_SCOPES, "ZohoCalendar.calendar.READ", "ZohoCalendar.event.READ", "ZohoCalendar.freebusy.READ"].join(" ") };
  const r = await stub().linkZoho("zc", `${BASE}/zoho/callback`, ZOHO_BASE_SCOPES, "au");
  if ("error" in r) throw new Error(r.error);
  zohoFake.freeBusy[Z] = times;
  return r.account.sub;
}

/** One account of each provider, each busy for an hour of DAY that the others have free. */
async function three() {
  const subs = {
    g: await google([gEvent("call", "2026-12-15T09:00:00+10:00", "2026-12-15T10:00:00+10:00")]),
    m: await microsoft([msEvent({ id: "review", subject: "Review", start: "2026-12-15T11:00:00+10:00", end: "2026-12-15T12:00:00+10:00" })]),
    z: await zoho([busy("20261215T140000+1000", "20261215T150000+1000")]),
  };
  hosts = [];
  return subs;
}
const at = (from: string, to: string) => ({ start: `2026-12-15T${from}:00+10:00`, end: `2026-12-15T${to}:00+10:00` });

describe("common free time", () => {
  it("is exact across Google, Microsoft and Zoho with different offsets and an all-day event", async () => {
    await google([gEvent("new-york", "2026-12-14T20:00:00-05:00", "2026-12-14T21:30:00-05:00")]); // 11:00 to 12:30 in Brisbane
    await microsoft([
      msEvent({ id: "brisbane", subject: "Stand-up", start: "2026-12-15T09:00:00+10:00", end: "2026-12-15T10:00:00+10:00", zone: "Australia/Brisbane" }),
      msEvent({ id: "leave", subject: "Leave", start: "2026-12-16", end: "2026-12-17", allDay: true, localMidnight: 600, zone: "Australia/Brisbane" }),
    ]);
    // 13:15 to 14:00 and 14:30 to 16:00 in Brisbane. The gaps before each are free for everyone but shorter than an hour.
    await zoho([busy("20261215T084500+0530", "20261215T093000+0530"), busy("20261215T100000+0530", "20261215T113000+0530")]);

    const r = await call({ account: "all", start: "2026-12-15T08:00:00+10:00", end: "2026-12-17T08:00:00+10:00", duration_minutes: 60 });
    expect(r.json).toEqual({
      checked: ["g", "m", "z"],
      free: [
        { start: "2026-12-15T08:00:00+10:00", end: "2026-12-15T09:00:00+10:00" },
        { start: "2026-12-15T10:00:00+10:00", end: "2026-12-15T11:00:00+10:00" },
        { start: "2026-12-15T16:00:00+10:00", end: "2026-12-16T00:00:00+10:00" },
        { start: "2026-12-17T00:00:00+10:00", end: "2026-12-17T08:00:00+10:00" },
      ],
      complete: true,
      not_checked: [],
      errors: [],
    });
  });

  it("is exact over the end of daylight saving, with an all-day event on the 25 hour day", async () => {
    // Sydney goes from +11:00 to +10:00 on 4 April 2027. The answer keeps the offset of the request's start.
    await google([
      gEvent("before", "2027-04-03T09:00:00+11:00", "2027-04-03T10:00:00+11:00"),
      gEvent("after", "2027-04-05T09:00:00+10:00", "2027-04-05T10:00:00+10:00"),
    ]);
    await microsoft([{ ...msEvent({ id: "leave", subject: "Leave", start: "2027-04-04T00:00:00+11:00", end: "2027-04-05T00:00:00+10:00", zone: "Australia/Sydney" }), isAllDay: true }]);
    await zoho([busy("20270404T200000-0400", "20270404T210000-0400")]); // 10:00 to 11:00 in Sydney on the 5th

    const r = await call({ account: "all", start: "2027-04-03T00:00:00+11:00", end: "2027-04-06T00:00:00+10:00", duration_minutes: 30 });
    expect(r.json.complete).toBe(true);
    expect(r.json.free).toEqual([
      { start: "2027-04-03T00:00:00+11:00", end: "2027-04-03T09:00:00+11:00" },
      { start: "2027-04-03T10:00:00+11:00", end: "2027-04-04T00:00:00+11:00" },
      { start: "2027-04-05T01:00:00+11:00", end: "2027-04-05T10:00:00+11:00" },
      { start: "2027-04-05T12:00:00+11:00", end: "2027-04-06T01:00:00+11:00" },
    ]);
  });

  it("is empty but complete when the accounts are never free together", async () => {
    await google([gEvent("morning", "2026-12-15T08:00:00+10:00", "2026-12-15T13:00:00+10:00")]);
    await microsoft([msEvent({ id: "afternoon", subject: "Afternoon", start: "2026-12-15T13:00:00+10:00", end: "2026-12-15T18:00:00+10:00" })]);
    expect((await call({ account: "all", ...DAY })).json).toMatchObject({ checked: ["g", "m"], free: [], complete: true });
  });

  it("covers only the accounts in a list, each read once however often it is named", async () => {
    await three();
    const r = await call({ account: ["g", "z", G.toUpperCase()], ...DAY });
    expect(r.json).toEqual({
      checked: ["g", "z"],
      free: [at("08:00", "09:00"), at("10:00", "14:00"), at("15:00", "18:00")],
      complete: true,
      not_checked: [],
      errors: [],
    });
    expect(hosts.filter((h) => h === "gapi.test")).toHaveLength(1);
    expect(requestsTo("m")).toBe(0);
    // Some clients send a list as a string.
    for (const account of ['["g","z"]', "g,z", "g, z"]) expect((await call({ account, ...DAY })).json).toEqual(r.json);
  });

  it("finds a range as long as the whole window when the window has a fraction of a second", async () => {
    await google([]);
    await microsoft([]);
    const r = await call({ account: "all", start: "2026-12-15T08:00:00.500Z", end: "2026-12-15T09:00:00.500Z", duration_minutes: 60 });
    expect(r.json).toMatchObject({ free: [{ start: "2026-12-15T08:00:00+00:00", end: "2026-12-15T09:00:00+00:00" }], complete: true });
  });

  it("refuses a list that names an unknown account, before any request", async () => {
    await three();
    const r = await call({ account: ["g", "nobody"], ...DAY });
    expect(r).toMatchObject({ ok: false, text: expect.stringContaining('No account matches "nobody"') });
    expect((await call({ account: [], ...DAY })).text).toMatch(/^Invalid arguments: account/);
    expect((await call({ account: ["all", "g"], ...DAY })).text).toMatch(/^Invalid arguments: account: .*"all" on its own/);
    expect(hosts).toEqual([]);
  });
});

describe("accounts that could not be checked", () => {
  const free = {
    g: [at("08:00", "11:00"), at("12:00", "14:00"), at("15:00", "18:00")],
    m: [at("08:00", "09:00"), at("10:00", "14:00"), at("15:00", "18:00")],
    z: [at("08:00", "09:00"), at("10:00", "11:00"), at("12:00", "18:00")],
  };
  const others = { g: ["m", "z"], m: ["g", "z"], z: ["g", "m"] };

  it.each(["g", "m", "z"] as const)("names an account that failed and is not complete (%s)", async (account) => {
    await three();
    down = { g: /^gapi\.test$/, m: /^graph\.test$/, z: /^calendar\.zoho/ }[account];
    const r = await call({ account: "all", ...DAY });
    expect(r.json).toEqual({ checked: others[account], free: free[account], complete: false, not_checked: [], errors: [{ account, error: expect.stringMatching(/\b500\b/) }] });
  });

  it.each(["g", "m", "z"] as const)("names an account with Calendar off as not checked, with no request for it (%s)", async (account) => {
    const subs = await three();
    await stub().setSwitch(subs[account], { group: "calendar" }, false);
    for (const asked of ["all", ["g", "m", "z"]]) {
      const r = await call({ account: asked, ...DAY });
      expect(r.json).toEqual({
        checked: others[account], free: free[account], complete: false, errors: [],
        not_checked: [{ account, error: expect.stringMatching(/the Calendar switch is off/) }],
      });
    }
    expect(requestsTo(account)).toBe(0);
  });

  it("gives an error, not a free day, when no account could be read", async () => {
    const subs = await three();
    down = /^(gapi|graph)\.test$|^calendar\.zoho/;
    const failed = await call({ account: "all", ...DAY });
    expect(failed.ok).toBe(false);
    for (const alias of ["g", "m", "z"]) expect(failed.text).toMatch(new RegExp(`^${alias}: `, "m"));

    hosts = [];
    for (const sub of Object.values(subs)) await stub().setSwitch(sub, { group: "calendar" }, false);
    expect(await call({ account: "all", ...DAY })).toMatchObject({ ok: false, text: expect.stringMatching(/^No account can run find_free_time\./) });
    expect(hosts).toEqual([]);
  });
});

describe("limits", () => {
  const vars = env as unknown as { SUBREQUEST_BUDGET?: string };
  beforeEach(() => {
    vars.SUBREQUEST_BUDGET = "30";
  });
  afterEach(() => {
    delete vars.SUBREQUEST_BUDGET;
  });

  it("keeps to 10 accounts and the call budget, and names an account past either", async () => {
    // The Outlook account holds 4 pages of events, and its share of 30 calls is a token refresh and 2 pages.
    msFake.calendarPageSize = 1;
    await microsoft(Array.from({ length: 4 }, (_, i) => msEvent({ id: `e${i}`, subject: `Event ${i}`, start: `2026-12-15T0${i}:00:00Z`, end: `2026-12-15T0${i}:30:00Z` })));
    const names = Array.from({ length: 11 }, (_, i) => `g${i}`);
    for (const name of names) await google([], `${name}@example.test`);
    hosts = [];
    const r = await call({ account: ["m", ...names], ...DAY });
    expect(r.json).toMatchObject({
      checked: names.slice(0, 9),
      complete: false,
      errors: [{ account: "m", error: expect.stringMatching(/too many events/i) }],
      not_checked: names.slice(9).map((account) => ({ account, error: expect.stringMatching(/capped at 10 accounts/) })),
    });
    expect(hosts.filter((h) => h === "graph.test")).toHaveLength(2);
    expect(hosts.length).toBeLessThanOrEqual(30);
  });
});

describe("one account", () => {
  it("gives the same answer as before", async () => {
    await three();
    for (const account of ["g", "default"]) expect((await call({ account, ...DAY })).json).toEqual({ account: "g", free: [at("08:00", "09:00"), at("10:00", "18:00")] });
  });

  it("is the only form that takes calendar_ids", async () => {
    await three();
    for (const account of ["all", "ALL", ["g", "m"]]) {
      expect((await call({ account, ...DAY, calendar_ids: [G] })).text).toMatch(/^Invalid arguments: calendar_ids: .*one account/);
    }
    expect(hosts).toEqual([]);
    expect((await call({ account: "g", ...DAY, calendar_ids: [G] })).ok).toBe(true);
  });
});
