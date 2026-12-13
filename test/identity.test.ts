import { env } from "cloudflare:workers";
import { describe, expect, it } from "vitest";
import { identityFromIdToken } from "../src/google";
import { idToken } from "./fake-google";

describe("Google identity", () => {
  it("keeps a Google-hosted profile picture", () => {
    const id = identityFromIdToken(env as never, idToken({ sub: "1", email: "Pat@Example.test", picture: "https://lh3.googleusercontent.com/a/abc=s96-c" }));
    expect(id).toEqual({ sub: "1", email: "pat@example.test", workspace: false, picture: "https://lh3.googleusercontent.com/a/abc=s96-c" });
  });

  it("ignores a picture that is not on Google's image host", () => {
    for (const picture of ["http://lh3.googleusercontent.com/a/x", "https://evil.test/a.png", "https://lh3.googleusercontent.com.evil.test/a", 7]) {
      expect(identityFromIdToken(env as never, idToken({ sub: "1", email: "pat@example.test", picture }))).not.toHaveProperty("picture");
    }
  });
});
