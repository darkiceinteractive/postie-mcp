import { describe, expect, it } from "vitest";
import { decryptToken, encryptToken } from "../src/crypto";

const KEY = "AAECAwQFBgcICQoLDA0ODxAREhMUFRYXGBkaGxwdHh8=";

describe("refresh token encryption", () => {
  it("round-trips with the same sub", async () => {
    const sealed = await encryptToken(KEY, "1//refresh-token", "sub-123");
    expect(sealed.ciphertext).not.toContain("refresh-token");
    expect(await decryptToken(KEY, sealed, "sub-123")).toBe("1//refresh-token");
  });

  it("uses a fresh IV per record", async () => {
    const a = await encryptToken(KEY, "same", "sub-1");
    const b = await encryptToken(KEY, "same", "sub-1");
    expect(a.iv).not.toBe(b.iv);
    expect(a.ciphertext).not.toBe(b.ciphertext);
  });

  it("fails to decrypt with the wrong sub (AAD)", async () => {
    const sealed = await encryptToken(KEY, "1//refresh-token", "sub-123");
    await expect(decryptToken(KEY, sealed, "sub-999")).rejects.toThrow();
  });

  it("fails with the wrong key", async () => {
    const sealed = await encryptToken(KEY, "x", "sub-1");
    await expect(decryptToken("BAECAwQFBgcICQoLDA0ODxAREhMUFRYXGBkaGxwdHh8=", sealed, "sub-1")).rejects.toThrow();
  });
});
