import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { http, HttpResponse } from "msw";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import type { AccountView } from "../src/hub";
import { MS_BASE_SCOPES, MS_SCOPES } from "../src/microsoft";
import { ZOHO_BASE_SCOPES } from "../src/zoho";
import { fake, installFake, useHandlers } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, zohoFake } from "./fake-zoho";
import { seed, stub } from "./helpers";
import { ALL_SCOPES } from "./scopes";

const base = "https://example.test";
const address = "recover@example.test";
const sql = (q: string, ...args: unknown[]) => runInDurableObject(stub(), (_i, state) =>
  state.storage.sql.exec(q, ...args).toArray());
const configureMs = () => stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
const configureZoho = () => stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
const search = (account: string) => stub().callTool("search", { account, query: "sample" }, base);
const mints = () => zohoFake.calls.filter(c => c.kind === "token");

function linkMs(id: string, email = address, expectSub?: string, scopes = MS_BASE_SCOPES) {
  const code = crypto.randomUUID();
  msFake.codes[code] = { id, email, scope: scopes.join(" "), refresh: "msrt-" + email };
  return stub().linkMicrosoft(code, base + "/microsoft/callback", scopes, expectSub);
}

function linkZoho(zuid: number, email = address, expectSub?: string, scope = ZOHO_BASE_SCOPES.join(" ")) {
  const code = crypto.randomUUID();
  zohoFake.codes[code] = { zuid, email, scope };
  return stub().linkZoho(code, base + "/zoho/callback", ZOHO_BASE_SCOPES, "au", expectSub);
}

async function microsoft(scopes = MS_BASE_SCOPES) {
  await configureMs();
  const result = await linkMs(crypto.randomUUID(), address, undefined, scopes);
  if ("error" in result) throw new Error(result.error);
  return result.account;
}

async function zoho() {
  await configureZoho();
  const result = await linkZoho(8200001);
  if ("error" in result) throw new Error(result.error);
  return result.account;
}

const photoRequests: string[] = [];
const photo = { type: "image/png", size: 3, status: 200 };
beforeAll(() => {
  useHandlers(http.get("https://photos.test/*", ({ request }) => {
    photoRequests.push(request.url);
    return new HttpResponse(new Uint8Array(photo.size).fill(12), {
      status: photo.status,
      headers: photo.type ? { "content-type": photo.type } : {},
    });
  }));
  installFake();
});
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  photoRequests.length = 0;
  Object.assign(photo, { type: "image/png", size: 3, status: 200 });
  await reset();
  await abortAllDurableObjects();
});

describe("saved provider configuration", () => {
  it("refuses to exchange a code without a configured app or supported Zoho region", async () => {
    expect(await linkMs(crypto.randomUUID())).toEqual({ error: "microsoft_not_set_up" });
    expect(await linkZoho(8200001)).toEqual({ error: "zoho_not_set_up" });
    await configureZoho();
    expect(await stub().linkZoho(crypto.randomUUID(), base, ZOHO_BASE_SCOPES, "unknown")).toEqual({ error: "zoho_dc_unsupported" });
    expect(msFake.tokenForms).toHaveLength(0);
    expect(zohoFake.tokenForms).toHaveLength(0);
    expect(await stub().listAccounts()).toEqual([]);
  });

  it("treats unreadable Microsoft settings as unconfigured, then recovers after replacement", async () => {
    const a = await microsoft();
    await sql("UPDATE provider_config SET secret = ? WHERE provider = 'microsoft'", crypto.randomUUID());
    await abortAllDurableObjects();
    expect(await stub().microsoftState()).toEqual({ configured: false, fromEnv: false, clientId: "" });
    expect(await linkMs(crypto.randomUUID())).toEqual({ error: "microsoft_not_set_up" });
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok", error: "The Microsoft app is not set up on this server" });
    expect(msFake.tokenForms).toHaveLength(1);
    await configureMs();
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
    expect(await stub().listAccounts()).toEqual([a]);
  });

  it("reports an unreadable Zoho app when a cached token expires and resumes with valid settings", async () => {
    const a = await zoho();
    await sql("UPDATE provider_config SET secret = ? WHERE provider = 'zoho'", crypto.randomUUID());
    await sql("UPDATE access_tokens SET expires = 0 WHERE sub = ?", a.sub);
    await abortAllDurableObjects();
    expect(await stub().zohoState()).toEqual({ configured: false, fromEnv: false, clientId: "" });
    expect(await linkZoho(8200002)).toEqual({ error: "zoho_not_set_up" });
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok", error: "The Zoho app is not set up on this server" });
    expect(mints()).toHaveLength(0);
    await configureZoho();
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
    expect(mints()).toHaveLength(1);
    expect(await stub().listAccounts()).toEqual([a]);
  });
});

describe("reconnecting an existing account", () => {
  it("rejects another Microsoft identity and leaves the original alias, grants and switches intact", async () => {
    const a = await microsoft();
    await stub().setAlias(a.sub, "desk");
    const original = await stub().setSwitch(a.sub, { tool: "search" }, false) as AccountView;
    expect(await linkMs(crypto.randomUUID(), "other@example.test", a.sub, [MS_SCOPES.user])).toEqual({ error: "wrong_account" });
    expect(await stub().listAccounts()).toEqual([original]);
    expect(await search(original.alias)).toMatchObject({ ok: false, text: expect.stringContaining("switched off") });
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
    expect(msFake.calls.at(-1)?.mailbox).toBe(address);
  });

  it("rejects another Zoho identity before replacing the stored token or reading its folders", async () => {
    const a = await zoho();
    const original = await stub().setSwitch(a.sub, { group: "draft" }, false);
    const count = zohoFake.mailCalls().length;
    expect(await linkZoho(8200002, "other@example.test", a.sub)).toEqual({ error: "wrong_account" });
    expect(zohoFake.mailCalls().slice(count).map(c => c.path)).toEqual(["/accounts"]);
    expect(await stub().listAccounts()).toEqual([original]);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
    expect(zohoFake.mailCalls().at(-1)?.mailbox).toBe(address);
    expect(mints()).toHaveLength(0);
  });

  it("uses the requested Zoho grant if the exchange returns an empty scope list", async () => {
    await configureZoho();
    const r = await linkZoho(8200001, address, undefined, "");
    expect(r).toMatchObject({ account: { scopes: ZOHO_BASE_SCOPES, status: "ok" } });
  });

  it("blocks a refused Microsoft grant until the same subject reconnects and retains disabled tools", async () => {
    const id = crypto.randomUUID();
    await configureMs();
    const linked = await linkMs(id);
    if ("error" in linked) throw new Error(linked.error);
    const a = await stub().setSwitch(linked.account.sub, { tool: "search" }, false) as AccountView;
    msFake.invalidGrant.add("msrt-" + address);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "reauth_needed" });
    expect(await search(a.alias)).toMatchObject({ ok: false, text: expect.stringContaining("reauth_needed") });
    msFake.invalidGrant.clear();
    expect(await linkMs(id, address, a.sub)).toEqual({ account: a });
    expect(await search(a.alias)).toMatchObject({ ok: false, text: expect.stringContaining("switched off") });
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
  });

  it("does not clear a failed Google grant on a scope-only update, then restores only granted access", async () => {
    const a = await seed(address);
    fake.invalidGrant.add("rt-" + address);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "reauth_needed" });
    const relink = await stub().upsertAccount({ sub: a.sub, email: address, scopes: ALL_SCOPES });
    expect(relink.status).toBe("reauth_needed");
    fake.invalidGrant.clear();
    const partial = await seed(address, { scopes: ["openid"] });
    expect(partial.status).toBe("needs_scopes");
    expect(await search(a.alias)).toMatchObject({ ok: false, text: expect.stringContaining("needs_scopes") });
    expect(fake.calls.filter(c => c.kind === "gmail")).toEqual([]);
  });

  it("rechecks a previously refused partial Microsoft grant without enabling missing mail permissions", async () => {
    const a = await microsoft([MS_SCOPES.user, "profile", "openid"]);
    msFake.invalidGrant.add("msrt-" + address);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "reauth_needed" });
    msFake.invalidGrant.clear();
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "needs_scopes" });
    expect(msFake.tokenForms.at(-1)?.scope).toBe("offline_access " + MS_SCOPES.user);
    expect(await search(a.alias)).toMatchObject({ ok: false, text: expect.stringContaining("needs_scopes") });
  });

  it("keeps a repeated Graph refusal distinct from a revoked grant", async () => {
    const a = await microsoft();
    msFake.unauthorized.add(a.email);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok", error: "Microsoft Graph answered 401" });
    expect(msFake.calls.filter(c => c.path === "mailFolders/inbox")).toHaveLength(2);
    msFake.unauthorized.clear();
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
  });

  it("keeps identity-only Microsoft consent out of mail tools even after a successful check", async () => {
    const a = await microsoft(["openid", "profile", "email"]);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "needs_scopes" });
    const calls = msFake.calls.length;
    expect(await stub().listAccounts()).toEqual([a]);
    expect(await search(a.alias)).toMatchObject({ ok: false, text: expect.stringContaining("needs_scopes") });
    expect(msFake.calls).toHaveLength(calls);
  });

  it("reports a rejected replacement app without disclosing provider details or marking the user grant revoked", async () => {
    const a = await microsoft();
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
    expect(await stub().saveMicrosoftClient(MS_CLIENT_ID, crypto.randomUUID())).toEqual({ ok: true });
    expect(await search(a.alias)).toEqual({ ok: false, text: expect.stringMatching(/^Microsoft refused the app secret \(invalid_client\)/) });
    expect(await stub().listAccounts()).toEqual([a]);
    await configureMs();
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
  });
});

describe("stored Zoho state after a restart", () => {
  it.each(["unreadable", "nearly expired"])("replaces a %s token once and reuses the replacement", async problem => {
    const a = await zoho();
    if (problem === "unreadable") await sql("UPDATE access_tokens SET token = ? WHERE sub = ?", crypto.randomUUID(), a.sub);
    else await sql("UPDATE access_tokens SET expires = ? WHERE sub = ?", Date.now() + 90_000, a.sub);
    await abortAllDurableObjects();
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
    expect(mints()).toHaveLength(1);
    await abortAllDurableObjects();
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
    expect(mints()).toHaveLength(1);
  });

  it.each([null, "{", JSON.stringify({ dc: "au", accountId: "123", folders: {} })])(
    "requires relinking for missing or incomplete mailbox details (%s)", async meta => {
      const a = await zoho();
      const before = zohoFake.calls.length;
      await sql("UPDATE accounts SET meta = ? WHERE sub = ?", meta, a.sub);
      expect(await stub().checkAccount(a.sub)).toMatchObject({ error: expect.stringContaining("link it again") });
      expect(await search(a.alias)).toMatchObject({ ok: false, text: expect.stringContaining("no stored mailbox details") });
      expect(zohoFake.calls).toHaveLength(before);
      expect(await linkZoho(8200001, address, a.sub)).toEqual({ account: a });
      expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
    },
  );

  it("evicts a refused grant and blocks further mailbox calls until a fresh exchange", async () => {
    const a = await zoho();
    zohoFake.unauthorized.add(a.email);
    zohoFake.invalidCode.add("zrt-" + a.email);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "reauth_needed" });
    expect(await sql("SELECT sub FROM access_tokens")).toEqual([]);
    const before = zohoFake.calls.length;
    expect(await search(a.alias)).toMatchObject({ ok: false, text: expect.stringContaining("reauth_needed") });
    expect(zohoFake.calls).toHaveLength(before);
    zohoFake.unauthorized.clear();
    zohoFake.invalidCode.clear();
    expect(await linkZoho(8200001, address, a.sub)).toEqual({ account: a });
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
  });

  it("distinguishes temporary token throttling and mailbox errors from lost consent", async () => {
    const a = await zoho();
    await sql("UPDATE access_tokens SET expires = 0 WHERE sub = ?", a.sub);
    zohoFake.tokenLimited = true;
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok", error: expect.stringContaining("too many token requests") });
    zohoFake.failOnce.set("/accounts", { status: 403, detail: "denied" });
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok", error: "Zoho Mail answered 403" });
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "ok" });
  });

  it("cleans up local data when damaged mailbox details prevent revocation", async () => {
    const first = await seed("primary@example.test");
    const a = await zoho();
    const before = zohoFake.calls.length;
    expect(await stub().accountPhoto(a.sub)).toBeNull();
    expect(zohoFake.calls).toHaveLength(before);
    expect(await sql("SELECT sub FROM access_tokens")).toEqual([{ sub: a.sub }]);
    await sql("UPDATE accounts SET meta = NULL WHERE sub = ?", a.sub);
    expect(await stub().removeAccount(a.sub)).toEqual({ revoked: false });
    expect(await sql("SELECT sub FROM access_tokens")).toEqual([]);
    expect(await sql("SELECT sub FROM photos")).toEqual([]);
    expect(await stub().listAccounts()).toEqual([first]);
    expect(zohoFake.revoked).toEqual([]);
  });
});

describe("account editing and permission boundaries", () => {
  it("rejects incomplete discovery filters before querying a provider or exposing account details", async () => {
    await seed(address);
    expect(await stub().callTool("postie_status", { area: "unknown" }, base)).toEqual({ ok: false, text: "Invalid status filter." });
    const person = await stub().callTool("find_person", { name: " " }, base);
    expect(person).toMatchObject({ ok: false, text: expect.stringContaining("plain name") });
    expect(person.text).not.toContain(address);
    expect(fake.calls).toHaveLength(0);
  });

  it("does not insert a new account when a provider omits the refresh token", async () => {
    await runInDurableObject(stub(), async hub => {
      await expect(hub.upsertAccount({ sub: crypto.randomUUID(), email: address, scopes: ALL_SCOPES })).rejects.toThrow("no refresh token");
    });
    expect(await stub().listAccounts()).toEqual([]);
  });

  it("reserves routing aliases and makes duplicate or empty local parts unambiguous", async () => {
    const a = await seed("default@example.test");
    const b = await seed("default@other.test");
    expect([a.alias, b.alias]).toEqual(["default-1", "default-2"]);
    expect((await seed("___@example.test")).alias).toBe("account");
    expect((await seed("+++@example.test")).alias).toBe("account-2");
    for (const alias of ["all", "DEFAULT", "bad alias"]) {
      expect(await stub().setAlias(a.sub, alias)).toHaveProperty("error");
    }
    expect(await stub().setAlias(a.sub, b.alias.toUpperCase())).toEqual({ error: "Alias already in use" });
    expect((await stub().listAccounts())[0]).toEqual(a);
  });

  it("rejects edits to absent accounts, groups or tools without touching another account", async () => {
    const a = await seed(address);
    const missing = crypto.randomUUID();
    expect(await stub().setAlias(missing, "work")).toEqual({ error: "No such account" });
    expect(await stub().checkAccount(missing)).toBeNull();
    expect(await stub().linkScopes(a.sub, "microsoft", [])).toBeNull();
    expect(await stub().linkScopes(missing, "google", [])).toBeNull();
    await runInDurableObject(stub(), async hub => {
      expect(hub.setDefault(missing)).toEqual({ error: "No such account" });
      expect(hub.setSwitch(missing, { group: "send" }, true)).toEqual({ error: "No such account" });
      expect(hub.setSwitch(a.sub, { group: "unavailable" }, true)).toEqual({ error: "Unknown group" });
      expect(hub.setSwitch(a.sub, { tool: "unavailable" }, true)).toEqual({ error: "Unknown tool" });
      expect(await hub.removeAccount(missing)).toEqual({ error: "No such account" });
    });
    expect(await stub().listAccounts()).toEqual([a]);
    expect(fake.calls).toHaveLength(0);
  });

  it("allows local removal when the Google refresh token is unreadable", async () => {
    const a = await seed(address);
    await sql("UPDATE accounts SET refresh_token = ? WHERE sub = ?", crypto.randomUUID(), a.sub);
    expect(await stub().checkAccount(a.sub)).toEqual({ status: "unreadable", error: expect.stringContaining("cannot be read with the current TOKEN_KEY") });
    expect(await stub().removeAccount(a.sub)).toEqual({ revoked: false });
    expect(await stub().listAccounts()).toEqual([]);
    expect(fake.calls).toHaveLength(0);
  });
});

const googlePhoto = (sub: string = crypto.randomUUID(), path = "account=s32-c") => stub().upsertAccount({
  sub, email: address, scopes: ALL_SCOPES, refreshToken: crypto.randomUUID(), photoUrl: "https://photos.test/" + path,
});

describe("profile pictures", () => {
  it("skips unknown accounts and Google accounts without a photo URL", async () => {
    expect(await stub().accountPhoto(crypto.randomUUID())).toBeNull();
    expect(await sql("SELECT sub FROM photos")).toEqual([]);
    const a = await seed(address);
    expect(await stub().accountPhoto(a.sub)).toBeNull();
    expect(photoRequests).toEqual([]);
    expect(fake.calls).toHaveLength(0);
  });

  it("normalises a Google size suffix, caches for a week and invalidates on relink", async () => {
    const a = await googlePhoto();
    const image = await stub().accountPhoto(a.sub);
    expect(image?.type).toBe("image/png");
    expect(Array.from(new Uint8Array(image!.bytes))).toEqual([12, 12, 12]);
    await sql("UPDATE photos SET fetched_at = ? WHERE sub = ?", Date.now() - 6 * 86_400_000, a.sub);
    await abortAllDurableObjects();
    expect(await stub().accountPhoto(a.sub)).toEqual(image);
    expect(photoRequests).toEqual(["https://photos.test/account=s96-c"]);
    await sql("UPDATE photos SET fetched_at = ? WHERE sub = ?", Date.now() - 8 * 86_400_000, a.sub);
    photo.type = "image/webp";
    expect((await stub().accountPhoto(a.sub))?.type).toBe("image/webp");
    expect(photoRequests).toHaveLength(2);
    await googlePhoto(a.sub, "replacement=s48");
    expect(await sql("SELECT sub FROM photos")).toEqual([]);
    expect((await stub().accountPhoto(a.sub))?.type).toBe("image/webp");
    expect(photoRequests.at(-1)).toBe("https://photos.test/replacement=s96-c");
  });

  it.each([
    { type: "image/svg+xml", size: 12, status: 200 },
    { type: "", size: 12, status: 200 },
    { type: "image/jpeg", size: 256_001, status: 200 },
    { type: "image/png", size: 12, status: 404 },
  ])("caches only the absence of a rejected photo ($type, $size bytes, $status) for one day", async settings => {
    const a = await googlePhoto();
    Object.assign(photo, settings);
    expect(await stub().accountPhoto(a.sub)).toBeNull();
    expect(await sql("SELECT type, data FROM photos WHERE sub = ?", a.sub)).toEqual([{ type: "", data: null }]);
    Object.assign(photo, { type: "image/gif", size: 256_000, status: 200 });
    expect(await stub().accountPhoto(a.sub)).toBeNull();
    expect(photoRequests).toHaveLength(1);
    await sql("UPDATE photos SET fetched_at = ? WHERE sub = ?", Date.now() - 86_401_000, a.sub);
    const recovered = await stub().accountPhoto(a.sub);
    expect(recovered?.type).toBe("image/gif");
    expect(recovered?.bytes.byteLength).toBe(256_000);
    expect(photoRequests).toHaveLength(2);
  });

  it("does not retry or fetch the plain Microsoft picture after a 401", async () => {
    const a = await microsoft();
    msFake.unauthorized.add(a.email);
    expect(await stub().accountPhoto(a.sub)).toBeNull();
    expect(msFake.calls.filter(c => c.path.startsWith("photo")).map(c => c.path)).toEqual(["photos/96x96/$value"]);
    expect(await stub().listAccounts()).toEqual([a]);
  });

  it("avoids a negative photo cache entry when Microsoft needs reauthorisation", async () => {
    const a = await microsoft();
    msFake.invalidGrant.add("msrt-" + a.email);
    expect(await stub().accountPhoto(a.sub)).toBeNull();
    expect(await sql("SELECT sub FROM photos")).toEqual([]);
    msFake.invalidGrant.clear();
    msFake.photos[a.email] = "plain";
    expect((await stub().accountPhoto(a.sub))?.type).toBe("image/jpeg");
    expect(msFake.calls.filter(c => c.path.startsWith("photo")).map(c => c.path)).toEqual(["photos/96x96/$value", "photo/$value"]);
  });
});
