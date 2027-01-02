import { env } from "cloudflare:workers";
import { runInDurableObject } from "cloudflare:test";
import { describe, expect, it } from "vitest";
import { KvStore } from "../selfhost/kv.js";
import { publicOrigin, safeAssetPath } from "../selfhost/path-guard.js";
import { stub } from "./helpers";

describe("selfhost asset path guard", () => {
  it("passes ordinary paths through", () => {
    expect(safeAssetPath("/")).toBe("/");
    expect(safeAssetPath("/app.js")).toBe("/app.js");
  });

  it("rejects traversal, backslashes and NUL, plain or encoded", () => {
    for (const p of ["/../etc/passwd", "/a/%2e%2e/b", "/a%2F..%2Fb", "/a\\b", "/a%5Cb", "/a%00b", "/%zz", "/%252e%252e/x", "/a%255cb"]) {
      expect(safeAssetPath(p), p).toBeNull();
    }
  });
});

describe("selfhost PUBLIC_URL", () => {
  it("gives the origin of a full http or https address", () => {
    expect(publicOrigin("https://mail.example.test/some/path")).toBe("https://mail.example.test");
    expect(publicOrigin("http://127.0.0.1:8787")).toBe("http://127.0.0.1:8787");
  });

  it("refuses anything else instead of failing on every request", () => {
    for (const value of ["mail.example.test", "mail.example.test:8787", "https://", "ftp://mail.example.test", "/mail", " "]) expect(publicOrigin(value), value).toBeNull();
  });
});

describe("selfhost KvStore", () => {
  // KvStore only needs a DurableObjectState with SQL storage, so it runs inside an existing object's state.
  const withStore = <T>(fn: (kv: KvStore) => T) => runInDurableObject(stub(), (_i, state) => fn(new KvStore(state, env)));

  it("drops an expired key on read and hides it from list", async () => {
    await withStore((kv) => {
      const past = Math.floor(Date.now() / 1000) - 10;
      const future = Math.floor(Date.now() / 1000) + 1000;
      kv.put("old", "v", past);
      kv.put("new", "v", future);
      expect(kv.get("old")).toBeNull();
      expect(kv.get("new")).toBe("v");
      kv.put("old2", "v", past);
      expect(kv.list("", 10).keys.map((k: { name: string }) => k.name)).toEqual(["new"]);
    });
  });

  it("pages a prefix listing with a cursor", async () => {
    await withStore((kv) => {
      for (const k of ["p:1", "p:2", "p:3", "q:1"]) kv.put(k, "v");
      const first = kv.list("p:", 2);
      expect(first.keys.map((k: { name: string }) => k.name)).toEqual(["p:1", "p:2"]);
      expect(first.list_complete).toBe(false);
      const second = kv.list("p:", 2, first.cursor);
      expect(second.keys.map((k: { name: string }) => k.name)).toEqual(["p:3"]);
      expect(second.list_complete).toBe(true);
    });
  });
});
