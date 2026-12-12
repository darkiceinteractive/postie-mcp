# Postie

One MCP server for many Gmail and Microsoft (Outlook.com, Microsoft 365) mail accounts. Runs on Cloudflare Workers, or on standalone `workerd` (see `workerd.capnp`, `Dockerfile`). Phase 1 only: Read, Organise, Draft, Accounts tools; Send and Settings are declared and default off.

## Commands
- `npm install`, `npx tsc --noEmit`, `npx vitest run`. Run all before calling anything done and quote the output.
- `npx wrangler types` after changing `wrangler.jsonc`.
- `npm run build:selfhost` bundles to `dist/worker.js` for `workerd`.

## Rules
- Pin exact dependency versions. Runtime deps: `agents`, `@modelcontextprotocol/server`, `zod`, `@cloudflare/workers-oauth-provider`, plus `wrangler` for the installer in `cli/`. No router, UI framework, googleapis or MIME library.
- Every tool is one row in `src/tools.ts`; its Microsoft Graph version is the row's `outlook` handler from `src/outlook-tools.ts`. Calendar rows live in `src/calendar-tools.ts` and join `TOOLS`, with their handlers in `src/google-calendar.ts` and `src/outlook-calendar.ts`. Gating (scope AND switch) is enforced in `src/hub.ts`, never by the client or the UI.
- `PROVIDERS` in `src/providers.ts` says, per provider, its label, base scopes, scope matching, and which handler and scope of a row it uses. Provider calls that hold state (tokens, clients, revoke, check, photo, new mail) are an exhaustive `switch` in `src/hub.ts` ending in `unknownProvider()`. Never choose between providers with a ternary or `if`; a new provider must fail to compile until every site handles it. Code that belongs to one provider only (saving that provider's app, for example) may name it.
- A service (extra provider scopes an account may be given later) is one entry in `SERVICES` in `src/providers.ts`. Link routes and the accounts page read that table; do not hard-code a service id or scope in a route or in `public/app.js`. Nothing drops a scope: adding a service asks for the old scopes plus the new ones.
- Mail goes out only as a draft then `send_draft`. `src/mime.ts` emits only the allowed headers; no X- headers, no generator names, CR/LF rejected in every header value.
- Never write secret values anywhere (tests, fixtures, examples, docs). `.dev.vars.example` holds names and placeholders only. No account ids or domains in `wrangler.jsonc`.
- Nothing personal in tracked files. UI text names no AI tool or vendor.
- Tests use the fake Google in `test/fake-google.ts` and the fake Microsoft in `test/fake-microsoft.ts`. No network, no real mailboxes. Test values are fake.
- `wrangler deploy`, pushing and publishing need the owner's OK.
- Comments only where the why is not obvious.
