import { cloudflareTest } from "@cloudflare/vitest-plugin";
import { defineConfig } from "vitest/config";

export default defineConfig({
  plugins: [
    cloudflareTest({
      wrangler: { configPath: "./wrangler.jsonc" },
      miniflare: {
        bindings: {
          OWNER_EMAILS: "owner@example.test",
          TOKEN_KEY: "AAECAwQFBgcICQoLDA0ODxAREhMUFRYXGBkaGxwdHh8=",
          GOOGLE_CLIENT_ID: "test-client.apps.googleusercontent.com",
          GOOGLE_CLIENT_SECRET: "test-client-secret",
          GMAIL_API_BASE: "https://gmail.test",
          GOOGLE_OAUTH_BASE: "https://oauth.test",
          GOOGLE_AUTH_URL: "https://accounts.test/auth",
        },
      },
    }),
  ],
  test: { include: ["test/**/*.test.ts"] },
});
