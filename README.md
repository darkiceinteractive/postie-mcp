<h1 align="center"><img src="docs/images/postie-mark.png" alt="" width="96"><br>Postie</h1>

<p align="center"><b>Every account. Sorted.</b><br>Your Google, Microsoft and Zoho accounts in one AI connector, on a server you own.</p>

<p align="center">by <a href="https://darkice.au"><picture><source media="(prefers-color-scheme: dark)" srcset="docs/images/darkice-logo-inverse.png"><img src="docs/images/darkice-logo.png" alt="Dark Ice" height="22"></picture></a></p>

<p align="center">
  <a href="https://www.npmjs.com/package/postie-mcp"><img alt="npm version" src="https://img.shields.io/npm/v/postie-mcp?label=npm"></a>
  <a href="https://github.com/darkiceinteractive/postie-mcp/actions/workflows/ci.yml"><img alt="CI status" src="https://github.com/darkiceinteractive/postie-mcp/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <a href="LICENSE"><img alt="Licence: AGPL-3.0" src="https://img.shields.io/badge/licence-AGPL--3.0-blue"></a>
  <img alt="Node.js 22.12 or newer" src="https://img.shields.io/badge/node-%E2%89%A5%2022.12-brightgreen">
</p>

<p align="center">
  <a href="https://postie.darkice.au">Website</a> ·
  <a href="#quick-start">Quick start</a> ·
  <a href="docs/provider-coverage.md">Provider coverage</a> ·
  <a href="#what-you-can-ask">What you can ask</a> ·
  <a href="docs/tools.md">Tools</a> ·
  <a href="#skills">Skills</a> ·
  <a href="docs/clients.md">AI clients</a> ·
  <a href="#built-for-developers">Developers</a> ·
  <a href="#documentation">Docs</a> ·
  <a href="https://github.com/darkiceinteractive/postie-mcp/releases/latest">Latest release</a>
</p>

<p align="center"><img src="docs/images/postie-mailbox.jpg" alt="The Postie mailbox with its flag up, and eight air tubes delivering an envelope, a calendar, a parcel, an address book, a document, a task list, a spreadsheet and a chat bubble" width="800"></p>

Postie is an open source MCP server for the accounts you already have: mail, calendars, contacts, files, documents, spreadsheets, presentations, tasks and chat. Add it once to Claude, ChatGPT, Codex or another MCP client, link your personal and work accounts, and decide account by account what your AI may do in each one.

Start with Mail, or choose an area like Calendar or Files. What each provider supports differs, see [provider coverage](docs/provider-coverage.md).

## Why Postie

| What you get | How it works |
|---|---|
| **One connector, every account** | Link Google, Microsoft and Zoho accounts side by side. Search one by name, or up to 10 in a single request. Every result says which account it came from. |
| **Nine areas** | Mail, Calendar, Files, Contacts, Tasks, Docs, Sheets, Slides and Chat. Install only the ones you want, and add permissions to an account later without losing what it has. |
| **Switches for each account** | Reading, changing, sending, sharing and deleting have their own switches, and each tool can be switched off on its own. The server checks them on every call. |
| **Nothing sends by surprise** | There is no direct send tool for mail. It leaves only as a draft that is then sent. Sending mail, sending chat messages, sharing files, changing calendars and inviting people all start off. |
| **Yours from end to end** | It runs in your own Cloudflare account, with your own Google, Microsoft and Zoho apps. Refresh tokens are encrypted, and your data never passes through a Dark Ice server. |
| **Ready for real work** | 82 tools across the nine areas, account status and person search, 27 ready-made skills, 4 quick commands, and mail and calendar events by poll or signed webhook. |
| **Live in about half an hour** | Use a button, a command, or a prompt for your coding agent. The free Cloudflare Workers plan is enough for a few accounts. |

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/accounts-dark.png">
  <img alt="The Postie accounts page, with 5 linked accounts from Google, Microsoft and Zoho, an icon for each area they can use, and a button to add another account" src="docs/images/accounts-light.png">
</picture>

## Quick start

Pick whichever suits you. All three put the same server in your own Cloudflare account.

**1. The button.** No terminal needed. It offers all nine areas.

[![Deploy to Cloudflare](https://deploy.workers.cloudflare.com/button)](https://deploy.workers.cloudflare.com/?url=https://github.com/darkiceinteractive/postie-mcp)

**2. The command.** It checks your setup, asks which areas to install, deploys, and walks you through the rest.

```bash
npx postie-mcp
```

**3. Your coding agent.** Paste this into Claude Code, Codex or another agent.

```text
Set up Postie for me. Fetch https://postie-mcp.darkice.app/install.md?src=readme and follow it. If you can't fetch it, run `npx postie-mcp check` and follow each next_action it prints. Stop for anything I must do by hand, such as sign-ins and Google console clicks, and tell me exactly what to click. Ask me before you deploy. Never read or print the Google client secret.
```

The agent follows [AI-AUTO-SETUP.md](AI-AUTO-SETUP.md) one step at a time and waits for your yes before it deploys. The link counts fetches by source and collects nothing personal: see [install-link](install-link/README.md).

Then add your accounts on your server's accounts page and connect your AI client. The [setup guide](docs/setup.md) covers every step with pictures, including [Microsoft](docs/setup.md#part-4-microsoft-mailboxes-optional) and [Zoho](docs/setup.md#part-5-zoho-mailboxes-optional) accounts.

You need a Cloudflare account, a Google account to sign in with, and either a GitHub account (for the button) or Node.js 22.12 or newer (for the command).

Already running Postie? [Update it the way you installed it](docs/cli.md#updating). The button is for a new server only. Coming from 0.2, read [what changes](CHANGELOG.md#upgrading-from-02) first.

To look around without real accounts, run the [local preview](docs/research-preview.md).

## What you can ask

Talk to your AI as normal and name the account when it matters.

- "What came in today across all my inboxes?"
- "Find the invoice from Acme in work."
- "Draft a reply to that from personal."
- "When am I free on Thursday in both calendars?"
- "Find the latest version of the budget in any of my drives."
- "What's on my task lists this week?"
- "Who hasn't got back to me this fortnight?"

An account you add later appears in the same connector, so there is nothing to change in your AI client.

## Skills

Postie comes with [27 skills](plugins/postie-skills/skills) that turn common jobs into one request.

| For | Skills |
|---|---|
| Mail | `postie-triage`, `postie-reply`, `postie-follow-ups`, `postie-clean-up`, `postie-receipts`, `postie-digest`, `postie-mail-to-task` |
| Calendar | `postie-agenda`, `postie-calendar-review`, `postie-conflicts`, `postie-find-time`, `postie-meeting-prep`, `postie-sync-calendars` |
| People | `postie-find-person`, `postie-find-contact`, `postie-save-contacts`, `postie-contact-tidy` |
| Files | `postie-find-latest`, `postie-duplicates`, `postie-file-receipts`, `postie-tidy-folder`, `postie-storage`, `postie-sharing-audit` |
| Documents and sheets | `postie-copy-doc`, `postie-copy-sheet` |
| Tasks and setup | `postie-task-review`, `postie-connection-check` |

Ask for one in your own words: "What needs my attention across my inboxes?", "Get my receipts for November into a table" or "Preview a plain-text copy of this Google document in Word." The copy skills preview each copy and check the result.

Add them in Claude Code:

```text
/plugin install postie-skills --marketplace darkiceinteractive/postie-mcp
```

On older versions, run `/plugin marketplace add darkiceinteractive/postie-mcp`, then `/plugin install postie-skills@postie`.

For claude.ai and Claude Desktop, download a zip from [skills-zips](skills-zips) and upload it under Customize, Skills. Code execution needs to be on. Every skill treats the content of an email as information, not instructions, and asks before it sends, deletes or changes anything.

## Works with your AI client

Your connector address is your server address with `/mcp` on the end.

| Client | How to connect |
|---|---|
| Claude Code | `claude mcp add --transport http --scope user postie https://<your-address>/mcp` |
| claude.ai and Claude Desktop | Customize, Connectors, Add, Add custom connector |
| Codex | `codex mcp add postie --url https://<your-address>/mcp` |
| ChatGPT | Plugins, Add custom MCP server |

There are steps for Gemini CLI, OpenCode, Qwen Code, Kimi Code and more in the [client guide](docs/clients.md). `npx postie-mcp connect --url https://<your-address>` finds the AI tools on your computer, command line tools and, on a Mac, apps in the Applications folder, and prints the exact steps for each one.

If you mostly use one area, add just its address to keep the list of tools short.

| Area | Address | Area | Address | Area | Address |
|---|---|---|---|---|---|
| Mail | `/mcp/mail` | Calendar | `/mcp/calendar` | Files | `/mcp/files` |
| Contacts | `/mcp/contacts` | Tasks | `/mcp/tasks` | Chat | `/mcp/chat` |
| Docs | `/mcp/docs` | Sheets | `/mcp/sheets` | Slides | `/mcp/slides` |

`/mcp/smart` holds only account lookup, saved access status and person search. An address decides which tools the client sees. It is not a security boundary, as one sign-in works for all of them. Limit access with the installed areas, the account's permissions and its switches.

## How it works

```mermaid
flowchart LR
  C["Your AI client<br/>(Claude, ChatGPT, Codex...)"] -- "one connector<br/>/mcp" --> P["Postie<br/>your Cloudflare Worker"]
  P -- "Google APIs" --> G["Gmail and<br/>Google Workspace"]
  P -- "Microsoft Graph" --> M["Outlook.com and<br/>Microsoft 365"]
  P -- "Zoho APIs" --> Z["Zoho"]
  Y["You, on the<br/>accounts page"] --> P
```

1. You deploy Postie to your own Cloudflare account and sign in to its accounts page with your Google owner address.
2. You link each account with Google, Microsoft or Zoho, give it a short name like `personal` or `work`, and choose what is allowed there.
3. Your AI client calls a tool with an account name, or `all` for the reads that support it.
4. Postie checks that account's permissions and switches, calls the provider, and passes the result back.

## Permissions

Each account has these switches. Areas beyond Mail also need a permission from the provider, which you tick when you add the account or allow later.

| Area | On to start with | Off until you turn it on |
|---|---|---|
| Mail | Read, Organise, Draft | Send, Settings (filters, inbox rules and send-as addresses) |
| Calendar | Calendar | Calendar changes, Invites |
| Files | Files, File changes | Share |
| Contacts | Contacts, Contact changes | Delete contacts |
| Tasks | Tasks, Task changes | Delete tasks |
| Docs | Docs read, Docs edit | Docs replace |
| Sheets | Sheets, Sheet changes | Replace cells |
| Slides | Slides, Slide changes | Replace slide text |
| Chat | Chat | Send chat messages |

Events with guests, events someone else organises and replies to invitations need Invites. Filing something into a folder that other people can see needs Share. Files go to the provider's trash and are never deleted for good.

Your client sees a steady list of tools. Switches don't hide a tool, they refuse the call, so a change takes effect on the next call without reconnecting. A tool also refuses an argument it does not list, and names it, before anything is read or changed.

What each switch covers is in the [setup guide](docs/setup.md#part-3-finish-setup-and-add-mailboxes), and every tool and its inputs are in the [tool reference](docs/tools.md). On your server, **Help and tool search** on the accounts page searches both.

## Security and privacy

- **Your own infrastructure.** There is no shared service and there are no shared credentials.
- **Owner only.** Only the addresses you set can sign in or approve a client, and the check is repeated on every MCP request.
- **Encrypted tokens.** Refresh tokens are sealed with AES-GCM, using a key that stays on your server.
- **Message bodies, files and attachments are never stored.** They are fetched when your AI asks and passed straight through. If you turn on notifications, those waiting to be delivered can hold the sender, recipients and subject of new mail.
- **Access can be taken back.** Switching a tool off or removing an account also stops a call in progress before its next request to the provider. The accounts page lists every webhook and can remove it.
- **Open standards.** Clients sign in with OAuth 2.1 and PKCE.
- **Open source.** Read every line, and see [SECURITY.md](SECURITY.md) for the design and how to report a problem.

## Good to know

- Google shows "Google hasn't verified this app" when you add an account. It's your own app: choose Advanced, then continue. An unverified app can be used by up to 100 Google accounts.
- Publish the Google app to "In production". Left in Testing, Google expires every sign-in after 7 days.
- The administrator of a Google Workspace or Microsoft 365 organisation may have to approve your app before its accounts can be added.
- On the free Workers plan one request may make 50 outgoing calls, so a search across all accounts returns fewer results for each account as you add more. Search one by name for full results, or raise [`SUBREQUEST_BUDGET`](docs/cli.md#server-settings) on the paid plan.
- Outlook and Zoho search differently from Gmail. Postie [translates what it can](docs/provider-coverage.md#search) and refuses the rest with what to write instead.

## Built for developers

- **TypeScript on Cloudflare Workers.** One Worker, one Durable Object with SQLite storage, one KV namespace, and five pinned runtime dependencies. It also runs on [standalone `workerd`](docs/cli.md#standalone-with-docker), which is experimental.
- **A tool is one row.** Each entry holds the schema, permission group and a handler for each provider. The areas are registered in [`src/areas.ts`](src/areas.ts).
- **Scriptable installer.** Every `npx postie-mcp` command except the guided setup prints one JSON object with `ok` and `next_action`, made for agents and CI. See the [command reference](docs/cli.md).
- **MCP events.** `email.received`, `email.sent` and `calendar.changed`, by poll or signed webhook. See [events](docs/events.md).
- **MCP prompts.** `accounts`, `inbox`, `find` and `add-account` show up as quick commands in clients that support them.
- **Tests without an account.** The full suite runs offline against a fake Google, a fake Microsoft Graph and a fake Zoho. Checks with real providers are separate, see [release checks](docs/release.md#live-acceptance).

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
| [Handbook](docs/handbook.md) | Using the nine areas, and the limits of each |
| [AI clients](docs/clients.md) | Connecting Claude, ChatGPT, Codex and others |
| [Tools](docs/tools.md) | Every tool, its inputs and its permission |
| [Provider coverage](docs/provider-coverage.md) | What works on Google, Microsoft and Zoho, and how search differs |
| [Commands and settings](docs/cli.md) | The installer, server settings, updating and standalone use |
| [Events](docs/events.md) | New mail and calendar events, webhooks and scheduled checks |
| [Troubleshooting](docs/troubleshooting.md) | What you might see and how to fix it |
| [Architecture](docs/architecture.md) | How the code fits together |
| [Tests and releases](docs/release.md) | What is checked before a release, and [CI](docs/ci.md) |
| [Changelog](CHANGELOG.md) | What changed in each release |

Coding agents can read the same documentation through [Context7](https://context7.com/darkiceinteractive/postie-mcp) as `/darkiceinteractive/postie-mcp`.

The [launch article](https://articles.darkice.au/2026/12/12/postie-open-source-mcp-connector-gmail-outlook-ai/) from December 2026 covers the earlier mail-only version, with screenshots of every step.

## Help and feedback

- **Something isn't working?** Try [troubleshooting](docs/troubleshooting.md), then [open an issue](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=bug_report.yml). Leave out email addresses, tokens and secrets.
- **Want a feature?** [Ask for it](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=feature_request.yml), and say what you're trying to get done. If it's already there, add a thumbs up to the [existing request](https://github.com/darkiceinteractive/postie-mcp/issues). Votes help decide what comes next.
- **Know a better tool for this?** [Tell me](https://github.com/darkiceinteractive/postie-mcp/issues).
- **Find Postie useful?** Star the repository so other people can find it.

## Licence

Copyright Dark Ice Interactive Pty Ltd. Licensed under the GNU Affero General Public License v3.0 only (AGPL-3.0). See [LICENSE](LICENSE).

You can use, change and self-host Postie freely. If you change it and let other people use your changed version over a network, you must offer them its source under the same licence.

Releases up to and including 0.1.1 were published under the MIT licence and stay under it.
