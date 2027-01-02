import { reset, runInDurableObject } from "cloudflare:test";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { CalendarWatches } from "../src/calendar-watches";
import type { GoogleApiClient } from "../src/google-api";
import type { GraphClient } from "../src/graph";
import { stub } from "./helpers";

beforeEach(async () => { await reset(); });
const base = { id: "local", calendarId: "calendar", publicUrl: "https://example.test", active: () => true };

describe("calendar provider watches", () => {
  it("binds a Google watch to its token and confirmed resource, storing only the token hash", async () => {
    await runInDurableObject(stub(), async (_instance, state) => {
      const watches = new CalendarWatches(state.storage);
      let hint = { provider: "google" as const, subscription_id: "", token: "", resource_id: "resource" };
      const request = vi.fn(async (_method, _path, options) => {
        hint = { ...hint, subscription_id: options.body.id, token: options.body.token };
        expect(await watches.accept(hint)).toBeNull();
        return { id: options.body.id, resourceId: "resource", expiration: options.body.expiration };
      });
      const input = { ...base, provider: "google" as const, google: { request } as unknown as GoogleApiClient };
      await watches.maintain(input);
      expect(await watches.accept(hint)).toBe("local");
      expect(await watches.accept({ ...hint, token: "wrong" })).toBeNull();
      expect(await watches.accept({ ...hint, resource_id: "wrong" })).toBeNull();
      expect(JSON.stringify(state.storage.sql.exec("SELECT * FROM calendar_watches").toArray())).not.toContain(hint.token);
      await watches.maintain(input);
      expect(request).toHaveBeenCalledTimes(1);
      watches.remove("local");
      expect(await watches.accept(hint)).toBeNull();
    });
  });

  it("throttles an uncertain registration rather than creating duplicates", async () => {
    await runInDurableObject(stub(), async (_instance, state) => {
      const watches = new CalendarWatches(state.storage);
      const request = vi.fn().mockRejectedValue(new Error("timeout"));
      const input = { ...base, provider: "google" as const, google: { request } as unknown as GoogleApiClient };
      await watches.maintain(input);
      await watches.maintain(input);
      expect(request).toHaveBeenCalledTimes(1);
    });
  });

  it("renews Graph subscriptions and refuses expired or removed credentials", async () => {
    await runInDurableObject(stub(), async (_instance, state) => {
      const watches = new CalendarWatches(state.storage);
      let token = "";
      const request = vi.fn(async (method, _path, options) => {
        if (method === "POST") token = options.body.clientState;
        return { id: "remote", expirationDateTime: options.body.expirationDateTime };
      });
      const input = { ...base, provider: "microsoft" as const, graph: { request } as unknown as GraphClient };
      await watches.maintain(input);
      const hint = { provider: "microsoft" as const, subscription_id: "remote", token, resource_id: null };
      expect(await watches.accept(hint)).toBe("local");
      state.storage.sql.exec("UPDATE calendar_watches SET expires = ?", Date.now() + 30_000);
      await watches.maintain(input);
      expect(request.mock.calls[1][0]).toBe("PATCH");
      expect(await watches.accept(hint)).toBe("local");
      state.storage.sql.exec("UPDATE calendar_watches SET expires = ?", Date.now() - 1);
      expect(await watches.accept(hint)).toBeNull();
    });
  });

  it("does not bind a provider response after removal or loss of permission", async () => {
    await runInDurableObject(stub(), async (_instance, state) => {
      const watches = new CalendarWatches(state.storage);
      let enabled = true;
      const request = vi.fn(async (_method, _path, options) => {
        enabled = false;
        watches.remove("local");
        return { id: options.body.id, resourceId: "resource", expiration: options.body.expiration };
      });
      await watches.maintain({ ...base, active: () => enabled, provider: "google", google: { request } as unknown as GoogleApiClient });
      expect(state.storage.sql.exec("SELECT * FROM calendar_watches").toArray()).toHaveLength(0);
    });
  });

  it("shares Google watches per account and calendar, detaches synchronously and retires identifiers", async () => {
    await runInDurableObject(stub(), async (_instance, state) => {
      const watches = new CalendarWatches(state.storage);
      let hint = { provider: "google" as const, subscription_id: "", token: "", resource_id: "resource" };
      const request = vi.fn(async (_method, _path, options) => {
        hint = { ...hint, subscription_id: options.body.id, token: options.body.token };
        return { id: options.body.id, resourceId: "resource", expiration: options.body.expiration };
      });
      const common = { ...base, accountKey: "stable-account", provider: "google" as const, google: { request } as unknown as GoogleApiClient };
      await watches.maintain(common);
      await watches.maintain({ ...common, id: "second" });
      expect(request).toHaveBeenCalledTimes(1);
      expect((await watches.acceptAll(hint)).sort()).toEqual(["local", "second"]);
      const pending = watches.acceptAll(hint);
      watches.remove("local");
      expect(await pending).toEqual(["second"]);
      expect(await watches.acceptAll(hint)).toEqual(["second"]);
      watches.remove("second");
      expect(await watches.acceptAll(hint)).toEqual([]);
      expect(state.storage.sql.exec("SELECT * FROM calendar_watches").toArray()).toHaveLength(0);
      const retired = state.storage.sql.exec("SELECT * FROM calendar_watch_retired").toArray();
      expect(retired).toHaveLength(1);
      expect(JSON.stringify(retired)).not.toContain(hint.token);
      expect(request).toHaveBeenCalledTimes(1);
    });
  });

  it("shares Graph account-wide across calendar windows, but isolates accounts", async () => {
    await runInDurableObject(stub(), async (_instance, state) => {
      const watches = new CalendarWatches(state.storage);
      let count = 0, token = "";
      const request = vi.fn(async (_method, _path, options) => {
        count++; if (count === 1) token = options.body.clientState;
        return { id: `remote${count}`, expirationDateTime: options.body.expirationDateTime };
      });
      const common = { ...base, accountKey: "a", provider: "microsoft" as const, graph: { request } as unknown as GraphClient };
      await watches.maintain(common);
      await watches.maintain({ ...common, id: "other", calendarId: "other-calendar" });
      await watches.maintain({ ...common, id: "different", accountKey: "b" });
      expect(request).toHaveBeenCalledTimes(2);
      const hint = { provider: "microsoft" as const, subscription_id: "remote1", token, resource_id: null };
      expect((await watches.acceptAll(hint)).sort()).toEqual(["local", "other"]);
      expect(await watches.acceptAll({ ...hint, token: "bad" })).toEqual([]);
    });
  });

  it("does not duplicate a watch when concurrent maintain calls overlap", async () => {
    await runInDurableObject(stub(), async (_instance, state) => {
      const watches = new CalendarWatches(state.storage);
      let release!: () => void, began!: () => void;
      const started = new Promise<void>(resolve => { began = resolve; });
      const wait = new Promise<void>(resolve => { release = resolve; });
      const request = vi.fn(async (_method, _path, options) => { began(); await wait; return { id: options.body.id, resourceId: "resource", expiration: options.body.expiration }; });
      const common = { ...base, accountKey: "a", provider: "google" as const, google: { request } as unknown as GoogleApiClient };
      const first = watches.maintain(common);
      await started;
      await watches.maintain({ ...common, id: "other" });
      release(); await first;
      expect(request).toHaveBeenCalledTimes(1);
      expect(state.storage.sql.exec("SELECT * FROM calendar_watch_listeners").toArray()).toHaveLength(2);
    });
  });
});
