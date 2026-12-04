# Contributing

Thanks for looking. Postie is small on purpose: one job, done carefully. Fixes, tests and docs are always welcome. For a new feature, open an issue first so we can agree on the shape before you write it.

## Getting started

```bash
npm install
```

```bash
npm run check
```

That runs the type check, the server tests and the installer tests. Everything runs against a fake Google in `test/fake-google.ts`, so you don't need a Google project or a mailbox.

To see the account page without deploying:

```bash
node test/ui/stub-server.mjs
```

## Where things are

- `src/`: the server. `tools.ts` has one row per tool. `hub.ts` is the Durable Object that stores accounts and decides whether a tool may run.
- `public/`: the account page. Plain HTML, CSS and JavaScript.
- `cli/`: the installer behind `npx postie-mcp`. Node built-ins only.
- `site/`: the product page and guide.
- `test/`: server tests. `cli/test/`: installer tests.

## Rules

- Never put a secret value in code, tests, examples or docs. Test addresses use `example.test`.
- A tool is one row in `src/tools.ts` plus its handler. Whether it may run is decided in `src/hub.ts`, never in the page or the client.
- Mail goes out only as a draft, then `send_draft`. Outgoing mail carries no added headers.
- No new runtime dependencies without discussing it first. Pin exact versions.
- The account page works under a strict Content Security Policy: no inline styles or scripts.
- Add or change a test with every behaviour change, and run `npm run check` before you open a pull request.

## Ideas that would help

- Telling the client when new mail arrives.
- Calendar and Drive for the same linked accounts.
- Other mail providers.
- Testing the Docker path and writing it up.
