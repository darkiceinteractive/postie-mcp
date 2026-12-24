<h1 align="center"><img src="docs/images/postie-mark.png" alt="" width="72"><br>Postie</h1>

<p align="center"><b>Every Gmail and Outlook inbox, in one AI connector.</b><br>Gmail, Google Workspace, Outlook.com and Microsoft 365, personal and work, on a server you own.</p>

<p align="center">by <a href="https://darkice.au"><picture><source media="(prefers-color-scheme: dark)" srcset="docs/images/darkice-logo-inverse.png"><img src="docs/images/darkice-logo.png" alt="Dark Ice" height="22"></picture></a></p>

<p align="center">
  <a href="https://www.npmjs.com/package/postie-mcp"><img alt="npm version" src="https://img.shields.io/npm/v/postie-mcp?label=npm"></a>
  <a href="https://github.com/darkiceinteractive/postie-mcp/actions/workflows/ci.yml"><img alt="CI status" src="https://github.com/darkiceinteractive/postie-mcp/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <a href="LICENSE"><img alt="Licence: AGPL-3.0" src="https://img.shields.io/badge/licence-AGPL--3.0-blue"></a>
  <img alt="Node.js 22.12 or newer" src="https://img.shields.io/badge/node-%E2%89%A5%2022.12-brightgreen">
</p>

<p align="center">
  <a href="#quick-start">Quick start</a> ·
  <a href="#what-you-can-ask">What you can ask</a> ·
  <a href="docs/tools.md">Tools</a> ·
  <a href="#skills">Skills</a> ·
  <a href="docs/clients.md">AI clients</a> ·
  <a href="#built-for-developers">Developers</a> ·
  <a href="#documentation">Docs</a>
</p>

<p align="center"><img src="docs/images/postie-hero.jpg" alt="Your mail. Your AI. Your clarity. Mail from Google and Microsoft, work and personal, flows into one cube and leaves as a single clear line" width="800"></p>

Postie is an open source MCP server for email. Add it once to Claude, ChatGPT, Codex or another MCP client, link your personal and work mailboxes, and decide account by account what your AI may do in each one.

Claude's own connectors keep Google and Microsoft separate, and its Microsoft 365 connector takes one account at a time. Postie puts all of them behind one address.

## Why Postie

| What you get | How it works |
|---|---|
| **One connector, every mailbox** | Link Google and Microsoft accounts side by side. Search one by name, or up to 10 in a single request. Every result says which account it came from. |
| **Permissions for each account** | Read, Organise, Draft, Send and Settings have their own switches on every mailbox, and each tool can be switched off on its own. The server checks them on every call. |
| **Nothing sends by surprise** | There is no direct send tool. Mail leaves only as a draft that is then sent, and Send is off until you turn it on for that mailbox. |
| **Yours from end to end** | It runs in your own Cloudflare account, with your own Google and Microsoft apps. Refresh tokens are encrypted, and your mail never passes through a Dark Ice server. |
| **Ready for real work** | 23 mail tools, 6 ready-made skills, 4 quick commands, and new mail events by poll or signed webhook. |
| **Live in about half an hour** | Use a button, a command, or a prompt for your coding agent. The free Cloudflare Workers plan is enough for a few accounts. |

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/accounts-dark.png">
  <img alt="The Postie accounts page, with four linked Google and Microsoft mailboxes and a switch for each permission" src="docs/images/accounts-light.png">
</picture>

## Quick start

Pick whichever suits you. All three put the same server in your own Cloudflare account.

**1. The button.** No terminal needed.

[![Deploy to Cloudflare](https://deploy.workers.cloudflare.com/button)](https://deploy.workers.cloudflare.com/?url=https://github.com/darkiceinteractive/postie-mcp)

**2. The command.** It checks your setup, deploys, and walks you through the rest.

```bash
npx postie-mcp
```

**3. Your coding agent.** Paste this into Claude Code, Codex or another agent.

```text
Set up Postie for me. Fetch https://postie-mcp.darkice.app/install.md?src=readme and follow it. If you can't fetch it, run `npx postie-mcp check` and follow each next_action it prints. Stop for anything I must do by hand, such as sign-ins and Google console clicks, and tell me exactly what to click. Ask me before you deploy. Never read or print the Google client secret.
```

The agent follows [AI-AUTO-SETUP.md](AI-AUTO-SETUP.md) one step at a time and waits for your yes before it deploys. The link counts fetches by source and collects nothing personal: see [install-link](install-link/README.md).

Then add your mailboxes on your server's accounts page and connect your AI client. The [setup guide](docs/setup.md) covers every step with pictures, including [Microsoft mailboxes](docs/setup.md#part-4-microsoft-mailboxes-optional).

You need a Cloudflare account, a Google account to sign in with, and either a GitHub account (for the button) or Node.js 22.12 or newer (for the command).

## What you can ask

Talk to your AI as normal and name the account when it matters.

- "What came in today across all my inboxes?"
- "Find the invoice from Acme in work."
- "Draft a reply to that from personal."
- "Archive the newsletters in family and mark them read."
- "Who hasn't got back to me this fortnight?"
- "Get my receipts for November into a table."

A mailbox you add later appears in the same connector, so there is nothing to change in your AI client.

## Skills

Postie comes with 6 skills that turn common mail jobs into one request.

| Skill | What it does |
|---|---|
| `postie-triage` | Sorts unread mail into what needs a reply, what needs reading and what can wait |
| `postie-reply` | Drafts replies in your own voice, from the right account |
| `postie-follow-ups` | Finds mail you sent that hasn't had an answer, and offers a follow-up |
| `postie-clean-up` | Plans an inbox tidy-up and waits for your approval |
| `postie-receipts` | Pulls receipts and invoices from every account into one table |
| `postie-digest` | Writes a short morning digest across all of your accounts |

Add them in Claude Code:

```text
/plugin install postie-skills --marketplace darkiceinteractive/postie-mcp
```

On older versions, run `/plugin marketplace add darkiceinteractive/postie-mcp`, then `/plugin install postie-skills@postie`.

For claude.ai and Claude Desktop, download a zip from [skills-zips](skills-zips) and upload it under Customize, Skills. Code execution needs to be on. Every skill treats email content as information, not instructions. Replies are saved as drafts, and nothing is sent or tidied up until you say so.

## Works with your AI client

Your connector address is your server address with `/mcp` on the end.

| Client | How to connect |
|---|---|
| Claude Code | `claude mcp add --transport http --scope user postie https://<your-address>/mcp` |
| claude.ai and Claude Desktop | Customize, Connectors, Add, Add custom connector |
| Codex | `codex mcp add postie --url https://<your-address>/mcp` |
| ChatGPT | Plugins, Add custom MCP server |

There are steps for Gemini CLI, OpenCode, Qwen Code, Kimi Code and more in the [client guide](docs/clients.md). `npx postie-mcp connect --url https://<your-address>` finds the AI tools on your computer, command line tools and, on a Mac, apps in the Applications folder, and prints the exact steps for each one.

## How it works

```mermaid
flowchart LR
  C["Your AI client<br/>(Claude, ChatGPT, Codex...)"] -- "one connector<br/>/mcp" --> P["Postie<br/>your Cloudflare Worker"]
  P -- "Gmail API" --> G["Gmail and<br/>Google Workspace"]
  P -- "Microsoft Graph" --> M["Outlook.com and<br/>Microsoft 365"]
  Y["You, on the<br/>accounts page"] --> P
```

1. You deploy Postie to your own Cloudflare account and sign in to its accounts page.
2. You link each mailbox with Google or Microsoft, give it a short name like `personal` or `work`, and choose what is allowed there.
3. Your AI client calls a tool with an account name, or `all`.
4. Postie checks that account's switches, calls Gmail or Microsoft Graph, and passes the result straight back.

## Permissions

| Switch | What it allows | Default |
|---|---|---|
| Read | Search, check for new mail, open threads and attachments | on |
| Organise | Archive, mark read, star, label, trash and restore | on |
| Draft | Write, reply to, forward and edit drafts | on |
| Send | Send a draft | off |
| Settings | Gmail filters, Outlook inbox rules, send-as addresses | off |

A tool that is off for every account isn't offered to the model at all. Every tool and its inputs are in the [tool reference](docs/tools.md).

## Security and privacy

- **Your own infrastructure.** There is no shared service and there are no shared credentials.
- **Owner only.** Only the addresses you set can sign in or approve a client, and the check is repeated on every MCP request.
- **Encrypted tokens.** Refresh tokens are sealed with AES-GCM, using a key that stays on your server.
- **Message bodies and attachments are never stored.** They are fetched when your AI asks and passed straight through.
- **Open standards.** Clients sign in with OAuth 2.1 and PKCE.
- **Open source.** Read every line, and see [SECURITY.md](SECURITY.md) for the design and how to report a problem.

## Built for developers

- **TypeScript on Cloudflare Workers.** One Worker, one Durable Object with SQLite storage, one KV namespace, and five pinned runtime dependencies.
- **A tool is one row.** Each entry in [`src/tools.ts`](src/tools.ts) holds the schema, permission group and Gmail handler, next to its Microsoft Graph version.
- **Scriptable installer.** Every `npx postie-mcp` command except the guided setup prints one JSON object with `ok` and `next_action`, made for agents and CI. See the [command reference](docs/cli.md).
- **MCP events.** `email.received` and `email.sent`, by poll or signed webhook. See [events](docs/events.md).
- **MCP prompts.** `accounts`, `inbox`, `find` and `add-account` show up as quick commands in clients that support them.
- **Tests without a mailbox.** The full suite runs offline against a fake Google and a fake Microsoft Graph.

```bash
git clone https://github.com/darkiceinteractive/postie-mcp.git
cd postie-mcp
npm install
npm run check
```

Start with the [architecture](docs/architecture.md), then [CONTRIBUTING.md](CONTRIBUTING.md). Issues marked [help wanted](https://github.com/darkiceinteractive/postie-mcp/labels/help%20wanted) are a good way in.

## Documentation

| Guide | What's in it |
|---|---|
| [Setup](docs/setup.md) | From nothing to connected, step by step |
| [AI clients](docs/clients.md) | Connecting Claude, ChatGPT, Codex and others |
| [Tools](docs/tools.md) | Every tool, its inputs and its permission |
| [Commands and settings](docs/cli.md) | The installer, server settings and self-hosting |
| [Events](docs/events.md) | New mail events, webhooks and scheduled checks |
| [Troubleshooting](docs/troubleshooting.md) | What you might see and how to fix it |
| [Architecture](docs/architecture.md) | How the code fits together |
| [Changelog](CHANGELOG.md) | What changed in each release |

Coding agents can read the same documentation through [Context7](https://context7.com/darkiceinteractive/postie-mcp) as `/darkiceinteractive/postie-mcp`.

The launch article, with screenshots of every step: [Postie: one connector for all of your Google and Microsoft accounts](https://articles.darkice.au/2026/12/12/postie-open-source-mcp-connector-gmail-outlook-ai/) (also on [Medium](https://medium.com/@mattcrombie/postie-one-connector-for-all-of-your-google-and-microsoft-accounts-730650c6789d)).

## Help and feedback

- **Something isn't working?** Try [troubleshooting](docs/troubleshooting.md), then [open an issue](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=bug_report.yml). Leave out email addresses, tokens and secrets.
- **Want a feature?** [Ask for it](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=feature_request.yml), or add a thumbs up to an [existing request](https://github.com/darkiceinteractive/postie-mcp/issues). Votes help decide what comes next.
- **Find Postie useful?** Star the repository so other people can find it.

## Licence

Copyright Dark Ice Interactive Pty Ltd. Licensed under the GNU Affero General Public License v3.0 only (AGPL-3.0). See [LICENSE](LICENSE).

You can use, change and self-host Postie freely. If you change it and let other people use your changed version over a network, you must offer them its source under the same licence.

Releases up to and including 0.1.1 were published under the MIT licence and stay under it.
