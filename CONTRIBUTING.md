# Contributing

Thanks for looking. Postie is small on purpose: one job, done carefully. Fixes, tests and docs are always welcome. For a new feature, open an issue first so we can agree on the shape before you write it.

## Getting started

```bash
npm install
```

```bash
npm run check
```

That runs the type check, the server tests, the installer tests and, if Chrome is installed, the account page tests. Everything runs against a fake Google in `test/fake-google.ts` and a fake Microsoft Graph in `test/fake-microsoft.ts`, so you don't need a Google project, a Microsoft app or a mailbox.

To see the account page without deploying:

```bash
node test/ui/stub-server.mjs
```

## Where things are

[docs/architecture.md](docs/architecture.md) explains how a request moves through the code and where to make common changes. In short:

- `src/`: the server. `tools.ts` has one row per tool, with the Microsoft version of each in `outlook-tools.ts`. `hub.ts` is the Durable Object that stores accounts and decides whether a tool may run.
- `public/`: the account page. Plain HTML, CSS and JavaScript. Styles are written in `ui/app.css` and built with `npm run build:css`.
- `cli/`: the installer behind `npx postie-mcp`. Node built-ins only.
- `install-link/`: a small separate Worker that serves `AI-AUTO-SETUP.md` to coding agents and counts fetches by source.
- `plugins/postie-skills/`: the skills for Claude, packed into `skills-zips/` with `npm run build:skills`.
- `site/`: the product page and guide.
- `docs/`: the guides. A change to a tool, a command or a setting also changes its page there.
- `test/`: server tests. `test/ui/`: account page tests in headless Chrome. `cli/test/`: installer tests.

## Rules

- Never put a secret value in code, tests, examples or docs. Test addresses use `example.test`.
- A tool is one row in `src/tools.ts` plus its handler. Whether it may run is decided in `src/hub.ts`, never in the page or the client.
- Mail goes out only as a draft, then `send_draft`. Outgoing mail carries no added headers.
- No new runtime dependencies without discussing it first. Pin exact versions.
- The account page works under a strict Content Security Policy: no inline styles or scripts.
- Add or change a test with every behaviour change, and run `npm run check` before you open a pull request.

## Contributor agreement

Postie is licensed under the AGPL-3.0 and is owned by Dark Ice Interactive Pty Ltd. By opening a pull request you agree that:

- The contribution is your own work, or you have the right to submit it.
- You keep the copyright in your contribution.
- You grant Dark Ice Interactive Pty Ltd a perpetual, worldwide, non-exclusive, royalty-free, irrevocable licence to use, copy, modify, distribute, sublicense and relicense your contribution under any terms, including the AGPL-3.0 and other licences.

Sign off each commit with `git commit -s` to confirm this. Pull requests without a sign-off can't be merged.

## Where to start

Issues marked [help wanted](https://github.com/darkiceinteractive/postie-mcp/labels/help%20wanted) are ready for someone to pick up.
