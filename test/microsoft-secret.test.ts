import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { env, exports } from "cloudflare:workers";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { Env } from "../src/env";
import { MS_BASE_SCOPES, secretWarning } from "../src/microsoft";
import { SESSION_COOKIE, sealCookie } from "../src/session";
import { OWNER, fake, installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { seed, stub } from "./helpers";

const ORIGIN = "https://example.com";
const DAY = 86_400_000;
// The fake Microsoft answers invalid_client to any secret but MS_CLIENT_SECRET.
const REFUSED_SECRET = "fake-replaced-secret-0001";
const EXPIRES = "2027-06-30";
const daysBefore = (n: number) => Date.parse(`${EXPIRES}T09:00:00Z`) - n * DAY;
const vars = env as unknown as { MICROSOFT_CLIENT_ID?: string; MICROSOFT_CLIENT_SECRET?: string };

const save = (secret = MS_CLIENT_SECRET, expires?: string) => stub().saveMicrosoftClient(MS_CLIENT_ID, secret, expires);
const link = (email: string) => stub().upsertAccount({ sub: `ms:id-${email}`, email, refreshToken: `msrt-${email}`, scopes: MS_BASE_SCOPES, provider: "microsoft" });
const search = (account: string) => stub().callTool("search", { account, query: "numbers" }, ORIGIN);
const clock = (t: number) => { vi.useFakeTimers({ toFake: ["Date"] }); vi.setSystemTime(t); };
const sql = (q: string, ...args: unknown[]) => runInDurableObject(stub(), (_i, state) => state.storage.sql.exec(q, ...args).toArray());

async function api(path: string, body?: unknown) {
  const cookie = `${SESSION_COOKIE}=${await sealCookie(env as Env, "session", { email: OWNER, exp: Date.now() + DAY })}`;
  const res = await exports.default.fetch(new Request(ORIGIN + path, {
    headers: { origin: ORIGIN, cookie, "content-type": "application/json" },
    ...(body === undefined ? {} : { method: "POST", body: JSON.stringify(body) }),
  }));
  return { status: res.status, json: (await res.json()) as any };
}

const onPage = async () => (await api("/api/state")).json.microsoft.secretWarning;
async function inStatus(args: Record<string, unknown> = {}) {
  const report = JSON.parse((await stub().callTool("postie_status", args, ORIGIN)).text);
  return report.providers.find((p: { provider: string }) => p.provider === "microsoft")?.warning;
}

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  await reset();
  await abortAllDurableObjects();
});
afterEach(() => {
  vi.useRealTimers();
  vars.MICROSOFT_CLIENT_ID = "";
  vars.MICROSOFT_CLIENT_SECRET = "";
});

describe("the expiry date of the Microsoft app secret", () => {
  it.each([
    [31, undefined, ""],
    [30, "expiring", "in 30 days"],
    [1, "expiring", "tomorrow"],
    [0, "expiring", "today"],
    [-1, "expired", "expired on 2027-06-30"],
    [-400, "expired", "expired on 2027-06-30"],
  ] as const)("%i days before it: %s", (days, state, words) => {
    const warning = secretWarning(EXPIRES, daysBefore(days));
    expect(warning?.state).toBe(state);
    expect(warning?.text ?? "").toContain(words);
  });

  it("counts whole UTC days, and says nothing without a date", () => {
    expect(secretWarning(EXPIRES, Date.parse("2027-05-30T23:59:59Z"))).toBeNull();
    expect(secretWarning(EXPIRES, Date.parse("2027-05-31T00:00:00Z"))?.state).toBe("expiring");
    expect(secretWarning(EXPIRES, Date.parse("2027-06-30T23:59:59Z"))?.state).toBe("expiring");
    expect(secretWarning(EXPIRES, Date.parse("2027-07-01T00:00:00Z"))?.state).toBe("expired");
    expect(secretWarning(null, Date.now())).toBeNull();
  });

  it("warns on the accounts page and in postie_status from 30 days before, then says it expired", async () => {
    clock(daysBefore(200));
    expect(await save(MS_CLIENT_SECRET, EXPIRES)).toEqual({ ok: true });
    await link("pat@contoso.test");
    await seed("owner@example.test");

    clock(daysBefore(31));
    expect(await onPage()).toBeUndefined();
    expect(await inStatus()).toBeUndefined();

    clock(daysBefore(30));
    expect(await onPage()).toEqual({ state: "expiring", text: expect.stringMatching(/app secret expires on 2027-06-30 \(in 30 days\).*Provider apps/) });
    expect(await inStatus()).toBe((await onPage()).text);
    expect(await inStatus({ account: "pat" })).toBe((await onPage()).text);
    expect(await inStatus({ account: "owner" })).toBeUndefined();

    clock(daysBefore(-1));
    expect(await onPage()).toEqual({ state: "expired", text: expect.stringMatching(/app secret expired on 2027-06-30.*Provider apps/) });
    expect(await inStatus()).toBe((await onPage()).text);

    expect(await save()).toEqual({ ok: true });
    expect(await onPage()).toBeUndefined();
    expect(await inStatus()).toBeUndefined();
  });

  it("is optional, and refused when it is not a date still to come", async () => {
    clock(daysBefore(10));
    const post = (secretExpires?: unknown) => api("/api/microsoft", { clientId: MS_CLIENT_ID, clientSecret: MS_CLIENT_SECRET, ...(secretExpires === undefined ? {} : { secretExpires }) });
    for (const bad of ["30/06/2027", "2027-02-30", "2027-13-01", "soon", "2027-06-30T00:00:00Z", 20270630, "2027-06-19", ["2027-06-30"], [], { toString: 1 }])
      expect(await post(bad)).toEqual({ status: 400, json: { error: "bad_secret_expires" } });
    expect((await stub().microsoftState()).configured).toBe(false);
    for (const good of [undefined, null, "", " ", "2027-06-20", EXPIRES, "2099-12-31"]) expect(await post(good)).toEqual({ status: 200, json: { ok: true } });
  });

  it("gives no warning for an installation from before the date was kept, which still works", async () => {
    await save();
    await link("pat@contoso.test");
    await sql("ALTER TABLE provider_config DROP COLUMN secret_expires");
    await abortAllDurableObjects();
    expect((await search("pat")).ok).toBe(true);
    expect(await onPage()).toBeUndefined();
    expect(await inStatus()).toBeUndefined();
    clock(daysBefore(5));
    expect(await save(MS_CLIENT_SECRET, EXPIRES)).toEqual({ ok: true });
    expect((await onPage()).state).toBe("expiring");
  });

  it("gives no warning when the secret is a server variable, whatever was saved before", async () => {
    clock(daysBefore(5));
    await save(REFUSED_SECRET, EXPIRES);
    await link("pat@contoso.test");
    vars.MICROSOFT_CLIENT_ID = MS_CLIENT_ID;
    vars.MICROSOFT_CLIENT_SECRET = MS_CLIENT_SECRET;
    clock(daysBefore(-5));
    expect(await stub().microsoftState()).toEqual({ configured: true, fromEnv: true, clientId: MS_CLIENT_ID });
    expect(await onPage()).toBeUndefined();
    expect(await inStatus()).toBeUndefined();
    expect((await search("pat")).ok).toBe(true);
  });
});

describe("a Microsoft app secret that Microsoft refuses", () => {
  const SAVED = "Microsoft refused the app secret (invalid_client). It has expired or does not match the app. Create a new client secret in the Microsoft Entra admin center, then save its Value on the accounts page under Provider apps. Accounts do not need linking again.";

  it("is named in every error, marks no account, and a new secret makes the same accounts work again", async () => {
    await save(REFUSED_SECRET);
    const pat = await link("pat@contoso.test");
    const sam = await link("sam@contoso.test");
    msFake.mailboxes["pat@contoso.test"] = [msMessage({ id: "m1", conv: "c1", from: "bob@example.test", to: "pat@contoso.test", subject: "numbers", body: "Hello", date: "2026-11-20T09:00:00Z" })];
    const saved = await sql("SELECT sub, refresh_token, status FROM accounts ORDER BY sub");

    expect(await search("pat")).toEqual({ ok: false, text: SAVED });
    expect(await search("sam")).toEqual({ ok: false, text: SAVED });
    expect(JSON.parse((await search("all")).text).errors).toEqual([{ account: "pat", error: SAVED }, { account: "sam", error: SAVED }]);
    expect(await stub().checkAccount(pat.sub)).toEqual({ status: "ok", error: SAVED });
    expect((await stub().listAccounts()).map((a) => a.status)).toEqual(["ok", "ok"]);

    expect(await save()).toEqual({ ok: true });
    expect(JSON.parse((await search("pat")).text).threads).toHaveLength(1);
    expect((await search("sam")).ok).toBe(true);
    expect(await stub().checkAccount(sam.sub)).toEqual({ status: "ok" });
    expect(await sql("SELECT sub, refresh_token, status FROM accounts ORDER BY sub")).toEqual(saved);
  });

  it("names the variable when the secret is set on the server", async () => {
    vars.MICROSOFT_CLIENT_ID = MS_CLIENT_ID;
    vars.MICROSOFT_CLIENT_SECRET = REFUSED_SECRET;
    await link("pat@contoso.test");
    const text = "Microsoft refused the app secret (invalid_client). It has expired or does not match the app. Create a new client secret in the Microsoft Entra admin center, then set MICROSOFT_CLIENT_SECRET on the server to its Value. Accounts do not need linking again.";
    expect(await search("pat")).toEqual({ ok: false, text });
    expect((await stub().listAccounts())[0].status).toBe("ok");
  });

  it("does not leave the account without its picture once the secret is replaced", async () => {
    await save(REFUSED_SECRET);
    const pat = await link("pat@contoso.test");
    msFake.photos["pat@contoso.test"] = "sized";
    expect(await stub().accountPhoto(pat.sub)).toBeNull();
    await save();
    expect((await stub().accountPhoto(pat.sub))?.type).toBe("image/jpeg");
  });
});
