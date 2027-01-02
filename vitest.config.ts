import { cloudflareTest } from "@cloudflare/vitest-plugin";
import { defineConfig } from "vitest/config";

export default defineConfig({
  define: { POSTIE_TRACE_STEPS: JSON.stringify(process.env.npm_lifecycle_event === "test:e2e") },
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
          GOOGLE_API_BASE: "https://gapi.test",
          CHAT_API_BASE: "https://chat.test",
          GOOGLE_OAUTH_BASE: "https://oauth.test",
          GOOGLE_AUTH_URL: "https://accounts.test/auth",
          MICROSOFT_LOGIN_BASE: "https://mslogin.test",
          GRAPH_API_BASE: "https://graph.test",
          ZOHO_ACCOUNTS_BASE: "https://zohoaccounts.test",
          ZOHO_MAIL_BASE: "https://zohomail.test",
          // The pool always loads a developer's .dev.vars. Blank the optional settings so a
          // real value there cannot reach the tests; each test sets what it needs.
          MICROSOFT_CLIENT_ID: "",
          MICROSOFT_CLIENT_SECRET: "",
          ZOHO_CLIENT_ID: "",
          ZOHO_CLIENT_SECRET: "",
          SETUP_CODE: "",
          PUBLIC_URL: "",
          SUBREQUEST_BUDGET: "",
        },
      },
    }),
  ],
  test: {
    include: ["test/**/*.test.ts"],
    // The tests make thousands of tool calls, and each logs a line (src/call-log.ts) that would bury everything else.
    onConsoleLog: (log) => !log.startsWith('{"tool":'),
    coverage: {
      provider: "istanbul",
      include: ["src/**/*.ts"],
      reporter: ["text-summary", "json-summary", "html"],
      // Just under what was measured, so that a drop fails CI. Raise these when coverage rises.
      thresholds: { statements: 95, branches: 91, functions: 98, lines: 98 },
    },
  },
});
