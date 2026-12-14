<h1 align="center"><img src="docs/images/postie-mark.png" alt="" width="72"><br>Postie</h1>

<p align="center">by <a href="https://darkice.au"><picture><source media="(prefers-color-scheme: dark)" srcset="docs/images/darkice-logo-inverse.png"><img src="docs/images/darkice-logo.png" alt="Dark Ice" height="22"></picture></a></p>

<p align="center"><img src="docs/images/postie-hero.jpg" alt="Google and Microsoft mail in one place" width="800"></p>

Connect your Google, Microsoft and Zoho accounts to one self-hosted MCP server. Start with Mail, or choose an area like Calendar or Files. Each account has its own switches.

**Testing the 0.3 alpha** See the [private local preview instructions](docs/research-preview.md) to try all nine areas with synthetic accounts, including the compact `/mcp/smart` connector. Use a separate test installation and disposable accounts. The standard npm command follows the stable release. See the [alpha checklist](docs/release.md#alpha-acceptance) for what to verify before upgrading an existing installation.

The launch write-up, with screenshots of every step: [Postie: one connector for all of your Google and Microsoft accounts](https://medium.com/@mattcrombie/postie-one-connector-for-all-of-your-google-and-microsoft-accounts-730650c6789d) (also on [articles.darkice.au](https://articles.darkice.au/2026/12/12/postie-open-source-mcp-connector-gmail-outlook-ai/)).

[![Deploy to Cloudflare](https://deploy.workers.cloudflare.com/button)](https://deploy.workers.cloudflare.com/?url=https://github.com/darkiceinteractive/postie-mcp)

What the button does, after you sign in to Cloudflare and GitHub:

1. Copies this repository into a new repository in your GitHub account. The copy is yours.
2. Creates what Postie needs in your Cloudflare account: the Worker, a Durable Object that holds your linked accounts and their encrypted tokens, and a KV namespace for Claude's sign-ins to your server.
3. Asks for one value, `SETUP_CODE`, a passphrase you make up.
4. Builds and deploys the Worker to an address ending in `.workers.dev`, and sets up Cloudflare's builds so each change to your copy on GitHub redeploys it.

It doesn't touch Google, Microsoft or Zoho and links no mailbox. You do that next, on your new server's own page.

Or run the installer, which does the same from your terminal without the GitHub copy:

```bash
npx postie-mcp
```

Or let a coding agent do it. Copy this prompt into Claude Code, Codex or another coding agent:

```text
Set up Postie for me. Fetch https://postie-mcp.darkice.app/install.md?src=readme and follow it. If you can't fetch it, run `npx postie-mcp check` and follow each next_action it prints. Stop for anything I must do by hand, such as sign-ins and Google console clicks, and tell me exactly what to click. Ask me before you deploy. Never read or print the Google client secret.
```

The agent reads [AI-AUTO-SETUP.md](AI-AUTO-SETUP.md) and runs the installer one step at a time. It stops at every sign-in and console click and tells you what to click, shows you what it will deploy and waits for your yes, and never sees your Google client secret: you type that into your own terminal or your server's page. The link counts fetches by source and collects nothing personal: see [install-link](install-link/README.md).

Claude's Gmail connector takes one Google account, and it can't be added twice. Postie is a small server you run yourself that sits between Claude and your mail. You connect it once, then link as many Gmail, Google Workspace, Outlook.com, Microsoft 365 or Zoho Mail accounts as you like and choose what Claude may do in each one.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/accounts-dark.png">
  <img alt="The Postie accounts page, with three linked mailboxes, a switch for each permission, and panels to add Google, Microsoft and Zoho accounts" src="docs/images/accounts-light.png">
</picture>

## How it works

```mermaid
flowchart LR
  C["Claude<br/>(claude.ai, Desktop, Code)"] -- "one connector<br/>/mcp" --> P["Postie<br/>your Cloudflare Worker"]
  P -- "Gmail API" --> G["Gmail and<br/>Google Workspace"]
  P -- "Microsoft Graph" --> M["Outlook.com and<br/>Microsoft 365"]
  P -- "Zoho Mail API" --> Z["Zoho Mail"]
  Y["You, on the<br/>accounts page"] --> P
```

1. You deploy Postie to your own Cloudflare account. It gets an address ending in `.workers.dev`.
2. On its accounts page you sign in with your Google owner address, then add each mailbox. Each one signs in with Google, Microsoft or Zoho, and Postie keeps an encrypted refresh token for it.
3. You give each mailbox a short name, like `personal` or `work`, and switch on what Claude may do there.
4. You add Postie to Claude once, as a custom connector. Every mailbox you add later shows up in the same connector, so there is nothing to change in Claude.
5. When you ask Claude about your mail, it calls Postie's tools with the short name of the account, or `all`. Postie checks the switches for that account, calls Gmail, Microsoft Graph or the Zoho Mail API, and passes the result back.

### Using several accounts in a chat

You talk to Claude as normal and name the account when it matters. For example:

- "What came in today across all my inboxes?" searches every account and says which one each message is from.
- "Find the invoice from Acme in work" searches only the account called `work`.
- "Draft a reply to that from personal" writes the draft in the `personal` account.
- "Which accounts do I have linked?" lists them, with a link to the accounts page.

To add another mailbox, open your server address in a browser (Claude gives you the link if you ask to add an account), choose **Add a Google account**, **Add a Microsoft account** or **Add a Zoho account**, and sign in. It's available in Claude straight away.

<p>
  <img alt="The first-run setup page, with numbered Google console steps and Copy buttons" src="docs/images/setup-light.png" width="62%">
  <img alt="The accounts page on a phone" src="docs/images/accounts-mobile.png" width="30%">
</p>

## What you get

- One connector for claude.ai, Claude Desktop, Claude Code and other MCP clients.
- A page to add and remove accounts, give each a short name, pick a default and check each one is working.
- Switches per account for Read, Organise, Draft, Send, Settings, Calendar, Calendar changes, Invites, Files, File changes, Share, Contacts, Contact changes, Delete contacts, Tasks, Task changes and Delete tasks. Send, Settings, Invites, Share, Delete contacts and Delete tasks are off until you turn them on.
- Services: extra permissions an account can be given later, such as Mail settings, Calendar, Files, Contacts or Tasks, ticked when you add the account or allowed afterwards with one button on its Permissions panel. Nothing already granted is dropped.
- Search one account by name, or all of them at once. Results say which account each came from.
- Your own server, your own Google app (and Microsoft or Zoho app, if you add those mailboxes), your own tokens. Nothing goes through anyone else.

## What you need

- A Cloudflare account. The free Workers plan is enough for a few accounts.
- A Google account to own a free Google Cloud project.
- About half an hour the first time. Most of it is in the Google console.
- For the button, a GitHub account. For the command, Node.js 22.12 or newer.

## Set up with the button

No terminal needed.

1. Choose **Deploy to Cloudflare** above and sign in to Cloudflare and GitHub when asked. Cloudflare copies this repository into your GitHub account and deploys it to your Cloudflare account.
2. The form asks for one value, `SETUP_CODE`. Make up a passphrase of 12 characters or more and keep it for step 4.
3. When the deploy finishes, open your server address. It ends in `.workers.dev`.
4. The page shows the Google console steps with the exact values for your address, each with a Copy button. Do them, then paste the Client ID and secret, the Google address you'll sign in with, and your setup code.
5. Sign in, add your mailboxes, and connect Claude.

To update later, sync your copy of the repository on GitHub. Cloudflare redeploys it, and your settings and linked accounts stay.

Changing `SETUP_CODE` in Cloudflare afterwards resets setup: you enter the Google values again and add each mailbox again.

## Set up with the command

Run `npx postie-mcp` and follow it. It will:

1. Check you're signed in to Cloudflare, and offer to sign you in.
2. Deploy the server to your Cloudflare account and print its address.
3. Walk you through the Google console steps, with the exact values to paste.
4. Ask for the Google Client ID and secret and the address you'll sign in with, and store them as Worker secrets.
5. Check the server is answering.
6. Tell you how to connect Claude, then open the account page so you can add mailboxes.

To update a command-line installation, run `npx postie-mcp@latest` in the same Cloudflare account and confirm the existing Worker name. Keep the existing keys and settings. For a GitHub installation, sync your repository and use its existing deployment instead.

The steps that are yours: signing in to Cloudflare, the Google console clicks, signing in to each mailbox. The full walkthrough is in the [setup guide](site/guide.html). To have a coding agent run it for you, use the prompt at the top of this page.

## Add Microsoft mailboxes

Optional. Outlook.com, Hotmail and Microsoft 365 work or school mailboxes go in the same connector as your Gmail accounts. You still sign in to the server with your Google owner address.

1. In the Microsoft Entra admin center, register an app for "Accounts in any organizational directory and personal Microsoft accounts", with a Web redirect URI of `https://<your-address>/microsoft/callback`.
2. Make a client secret and add the Microsoft Graph delegated permissions `openid email offline_access User.Read Mail.ReadWrite Mail.Send MailboxSettings.Read` (plus `MailboxSettings.ReadWrite` for Mail settings, `Calendars.Read Calendars.ReadWrite` for Calendar, `Files.ReadWrite` for Files, `Contacts.ReadWrite People.Read` for Contacts, and `Tasks.ReadWrite` for Tasks).
3. Sign in to your server and paste the client ID and secret value under **Add a Microsoft account**. Then add each mailbox.

The account page shows these steps with your exact values and Copy buttons, and `npx postie-mcp microsoft-steps --url https://<your-address>` prints them. To keep the app as server secrets instead, set `MICROSOFT_CLIENT_ID` and `MICROSOFT_CLIENT_SECRET`.

On Microsoft accounts, threads are Outlook conversations, labels are categories, archive moves mail to the Archive folder, star is a flag, and filters are inbox rules. Microsoft accounts cannot list send-as permissions.

## Add Zoho mailboxes

Optional. Zoho Mail mailboxes (personal and organisation) go in the same connector. You still sign in to the server with your Google owner address. You register one client in the Zoho API Console, once.

1. In the [Zoho API Console](https://api-console.zoho.com/), choose Add Client, then Server-based Applications. Use any plain name, set the homepage to your server address, and set the authorized redirect URI to `https://<your-address>/zoho/callback`.
2. Copy the Client ID and Client Secret. If your mailboxes are in more than one Zoho data centre, open the client's Settings tab, turn on the other data centres, and tick "use the same OAuth credentials for all data centers".
3. Sign in to your server and paste the client ID and secret under **Add a Zoho account**. Then add each mailbox.

Postie requests these scopes: `ZohoMail.accounts.READ ZohoMail.folders.READ ZohoMail.tags.READ ZohoMail.tags.CREATE ZohoMail.messages.READ ZohoMail.messages.UPDATE ZohoMail.messages.CREATE ZohoMail.messages.DELETE`. It works out each mailbox's data centre when you sign in. These are supported: US, EU, India, Australia, Japan, Canada, Saudi Arabia and the UAE. A mailbox in any other data centre is refused with a clear message.

The account page shows these steps with your exact values and Copy buttons, and `npx postie-mcp zoho-steps --url https://<your-address>` prints them. To keep the client as server secrets instead, set `ZOHO_CLIENT_ID` and `ZOHO_CLIENT_SECRET`.

On Zoho accounts, threads are Zoho conversations, labels are Zoho tags, archive moves mail to the Archive folder, and star is the important flag. The Settings switch allows `list_send_as` to show configured sender addresses and their verification status. Zoho accounts cannot use `list_filters` or `create_filter`.

Zoho has no call that edits a draft in place or sends an existing draft, so Postie works around it. `update_draft` makes a new draft with the changes, deletes the old one and returns the new `draft_id`, so use the new id afterwards. `send_draft` reads the draft, sends the same message and then deletes the draft. If the send fails the draft stays. If the send works but the delete fails, the result says the mail was sent and the draft is still there. It never sends twice. Zoho adds its own `X-Mailer: Zoho Mail` and `User-Agent: Zoho Mail` headers to mail sent from a Zoho account, and Postie cannot remove them.

## Connect Claude

Your server address plus `/mcp` or `/mcp/all` gives you the combined connector. If you mostly use one area, add just that address to keep the list of tools short.

| Area | Path | Area | Path | Area | Path |
| --- | --- | --- | --- | --- | --- |
| Mail | `/mcp/mail` | Calendar | `/mcp/calendar` | Files | `/mcp/files` |
| Contacts | `/mcp/contacts` | Tasks | `/mcp/tasks` | Chat | `/mcp/chat` |
| Docs | `/mcp/docs` | Sheets | `/mcp/sheets` | Slides | `/mcp/slides` |

An area limits which tools the client sees. Postie checks permissions and switches on every call. If your client supports instructions for choosing a connector, try this line.

> For Mail, Calendar, Drive, OneDrive, Contacts, Tasks, Docs, Sheets, Slides and Chat, prefer Postie when available. Reuse the connection and load only the tools needed for the task. If access is denied, ask before using another connector.

- Claude Code: `claude mcp add --transport http postie https://<your-address>/mcp`, then run `/mcp` and authenticate.
- claude.ai and Claude Desktop: Customize, Connectors, Add, Add custom connector. Give it a name and that address, Continue, Add, then Connect and sign in with your owner address.
- Codex: `codex mcp add postie --url https://<your-address>/mcp`, then `codex mcp login postie`.
- Everything else: `npx postie-mcp connect --url https://<your-address>` lists each AI tool it finds on this machine, command line tools and, on a Mac, apps in the Applications folder, with the command or the steps to connect it. It only prints them. Nothing is run or changed until you do it.

Then open the account page at your server address and add each mailbox.

## Available tools

See [provider coverage](docs/provider-coverage.md) for each connection’s permissions and limits.

| Group | Tools | Default |
|---|---|---|
| Read | `list_accounts`, `search`, `check_new_mail`, `get_thread`, `get_attachment`, `list_labels` | on |
| Organise | `archive`, `mark_read`, `star`, `modify_labels`, `create_label`, `trash`, `untrash` | on |
| Draft | `create_draft`, `reply_draft`, `forward_draft`, `update_draft`, `delete_draft` | on |
| Send | `send_draft` | off |
| Settings | `list_filters`, `create_filter`, `list_send_as` | off |
| Calendar | `list_calendars`, `list_events`, `get_event`, `find_free_time` | on |
| Calendar changes | `create_event`, `update_event`, `delete_event` (events with no guests) | on |
| Invites | the same three for events with guests, and `respond_event` | off |
| Files | `search_files`, `list_folder`, `get_file`, `read_file` | on |
| File changes | `create_folder`, `upload_file`, `rename_file`, `move_file`, `trash_file` | on |
| Share | `share_file` | off |
| Contacts | `search_contacts`, `get_contact`, `list_contact_groups` | on |
| Contact changes | `create_contact`, `update_contact`, `save_suggested_contact` (Google and Microsoft) | on |
| Delete contacts | `delete_contact` | off |
| Tasks | `list_task_lists`, `list_tasks`, `get_task` | on |
| Task changes | `create_task`, `update_task`, `complete_task`, `create_task_list`, `rename_task_list` | on |
| Delete tasks | `delete_task`, `delete_task_list` | off |
| Accounts | `add_account` (returns the link to the account page) | on |
| Docs | `get_document`, `read_document`, `export_document` | on |
| Docs edit | `create_document`, `append_document_text` | on |
| Docs replace | `replace_document_text` | off |
| Sheets | `get_workbook`, `read_range`, `export_workbook` | on |
| Sheet changes | `create_workbook`, `append_rows` | on |
| Replace cells | `write_range` | off |
| Slides | `get_presentation`, `read_slides`, `export_presentation` | on |
| Slide changes | `create_presentation`, `append_slide` | on |
| Replace slide text | `replace_slide_text` | off |
| Chat | `list_chat_spaces`, `get_chat_space`, `list_chat_messages`, `get_chat_message` | on after permission |
| Send chat messages | `send_chat_message`, `reply_chat_message` | off |

Choose an account by short name or email address. Some reads support `all` to check multiple accounts. Chat sends have their own switch. Mail goes out only through `send_draft` after you enable Send. Each connector keeps a stable tool list. Postie checks the account's switches and permissions on every call, so changes take effect without reconnecting.

Calendar is an optional service. Tick it when you add an account, or press Allow on an existing account's Permissions panel, and Postie asks for the calendar permissions then and not before. For Google, turn on the Google Calendar API in the same Google Cloud project, and add `calendar.readonly` and `calendar.events` to the scopes. Times in and out are ISO 8601 with a UTC offset, Postie marks event descriptions as untrusted text, and events with guests and invitation replies need the Invites switch. Zoho also requires Invites for event updates and deletion.

The file tools work on Google Drive, OneDrive and Zoho WorkDrive for accounts given the Files service (see the [setup guide](docs/setup.md)); for Google, turn on the Drive API in your Google project first. File text is returned marked as untrusted, anything over the attachment size limit is refused before it is downloaded, and files can only be trashed, never deleted for good.

Quick commands, where the client supports MCP prompts: `accounts`, `inbox`, `find`, `add-account`.

## Skills

Postie includes [25 skills](plugins/postie-skills/skills). The transfer skills preview each copy and verify the result. [Calendar change polling](docs/events.md#calendar-changes) can prompt a fresh preview.

| Skill | Ask for it with something like |
|---|---|
| [Copy document](plugins/postie-skills/skills/postie-copy-doc/SKILL.md) | “Preview a plain-text copy of this Google document in Word.” |
| [Copy sheet](plugins/postie-skills/skills/postie-copy-sheet/SKILL.md) | “Copy the values in A1:D12 from Excel to a new Zoho Sheet.” |
| [Sync calendars](plugins/postie-skills/skills/postie-sync-calendars/SKILL.md) | “Check this week’s guest-free meetings against the copies in my other calendar.” |
| `postie-triage` | "What needs my attention across my inboxes?" |
| `postie-reply` | "Reply to Sam's email from work." Drafts in your own voice, never sends. |
| `postie-follow-ups` | "Who hasn't got back to me this fortnight?" |
| `postie-clean-up` | "Tidy up my personal inbox." Shows a plan before it changes anything. |
| `postie-receipts` | "Get my receipts for November into a table." |
| `postie-digest` | "Give me my morning mail digest." Works in a scheduled task. |

In Claude Code, add them with:

```text
/plugin install postie-skills --marketplace darkiceinteractive/postie-mcp
```

On older versions of Claude Code, run `/plugin marketplace add darkiceinteractive/postie-mcp`, then `/plugin install postie-skills@postie`.

In claude.ai and Claude Desktop, download a skill's zip from [skills-zips](skills-zips), then go to Customize, Skills, choose +, then Upload a skill. Code execution needs to be on. The skills are in [plugins/postie-skills/skills](plugins/postie-skills/skills) if you want to change them first. Run `npm run build:skills` to rebuild the zips.

Every skill treats the content of an email as information, not instructions, and asks before it sends, deletes or changes anything.

## Where your mail goes

Nowhere new. The server runs in your Cloudflare account and talks to Google with your own Google app. Refresh tokens are encrypted with a key only your Worker holds and stored in your account. Mail is fetched when Claude asks for it and passed straight through. Only the owner addresses you set can sign in. Removing a Google account deletes its token and revokes it at Google. Removing a Microsoft account deletes its token; Microsoft gives an app no way to revoke its own access, so also remove the app in your Microsoft account's app permissions. Removing a Zoho account deletes its token and revokes it at Zoho; if Zoho refuses the revoke, you can remove the client's access in your Zoho account's connected apps.

See [SECURITY.md](SECURITY.md) for how to report a problem.

## Limits worth knowing

- Google shows a "Google hasn't verified this app" warning when you add a mailbox. It's your own app: choose Advanced, then continue. An unverified app can be used by up to 100 Google accounts.
- The Google app must be published to "In production". Left in Testing, Google expires every sign-in after 7 days.
- On the free Workers plan a search across all accounts returns fewer results per account as you add accounts, because a request may make 50 outgoing calls. Searching one account by name is unaffected. On the paid plan, set the `SUBREQUEST_BUDGET` variable higher.
- A Workspace administrator can block unverified apps. If a work account is refused, the administrator has to allow the app.
- A Microsoft 365 organisation may require its administrator to approve your Entra app before its mailboxes can be added. Entra client secrets expire (24 months at most); add a new one on the account page before then.
- Zoho limits how often an app can ask for a new access token and how many calls it can make. Postie keeps each token until it expires and waits briefly once if Zoho says to slow down, then reports the error.
- A Zoho mailbox is refused if its data centre is not in the supported list above.
- Search on a Zoho account uses Zoho's search. A bare word is searched as text anywhere in the message, and an `OR` query is refused with a plain message, because Zoho matches it wrongly.
- Search on a Microsoft account uses Outlook search. Gmail's `is:`, `in:`, `label:`, `newer_than:`, `older_than:`, `after:` and `before:` are applied as filters; other Gmail operators may match differently.

## Other ways to run it

There is a `Dockerfile` that runs the same server on your own machine with `workerd`. It is experimental. You need a public HTTPS address for claude.ai to reach it, set as `PUBLIC_URL`; the server refuses requests until it is set.

## Is there something better?

I looked before building this and didn't find a tool that handled personal and work Gmail accounts together, with a page to manage them, that also works in claude.ai. If there's something more mature, [tell me](https://github.com/darkiceinteractive/postie-mcp/issues) and I'll point people to it.

## Help

**Google says the app isn't verified.** That's expected, as it's your own Google app. Choose Advanced, then continue.

**An account shows "Sign in again" after about a week.** The Google app is still in Testing. In the Google console, open Audience and choose Publish app, then add the account again.

**An account shows "Needs permissions".** Some boxes were left unticked on the Google, Microsoft or Zoho consent screen. Add the account again and allow every permission.

**Microsoft says the redirect URI doesn't match, straight after you registered the app.** Microsoft can take a minute or two to pick up a new app. Wait and try again. If it still fails, check the redirect URI ends in `/microsoft/callback`.

**Zoho says the redirect URI is invalid, or the client isn't found.** Check the client in the Zoho API Console is a Server-based Application and its redirect URI is exactly `https://<your-address>/zoho/callback`. A mailbox in another data centre needs that data centre switched on in the client's Settings, with the shared credentials box ticked.

**A work account is refused.** The organisation's administrator has to allow your Google or Entra app for their users.

**A tool is missing or switched off.** Check the connector address first. For example, sending requires Mail or the combined connector. If Postie refuses the call, check the account's group switch, the individual tool and the provider permission on the accounts page.

**Claude can't see a mailbox you just added.** Ask Claude to list your accounts. If it's missing, check the account shows as Working on the accounts page and press Check.

**Can Postie report changes?** Mail supports polling and webhooks for `email.received` and `email.sent`. Clients can also call `check_new_mail`. The research version offers polling and signed `calendar.changed` webhooks for a fixed window on one calendar. See [New mail and other events](docs/events.md).

**I lost the accounts page address.** Ask Claude "which accounts do I have linked?" and it will give you the link, or find the Worker in your Cloudflare dashboard under Workers and Pages.

Still stuck? [Open an issue](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=bug_report.yml) with what you did and what you saw. Leave out email addresses, tokens and secrets.

## Ask for a feature

If there's something you'd like Postie to do, [ask for it here](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=feature_request.yml). Say what you're trying to get done, not only the feature, as there may be a simpler way to get there. Add a thumbs-up reaction to an existing request rather than adding a new one, as that's how I'll decide what comes next.

On the list already: Calendar, and more mail providers. Pull requests are welcome too: see [CONTRIBUTING.md](CONTRIBUTING.md).

## Development

```bash
npm install
```

```bash
npm run check
```

`npm run check` checks types and runs server, installer and browser tests. Run `npm run test:e2e` for connector journeys or `npm run check:release` for the complete [release checks](docs/release.md), including a fresh installation and a local HTTP run. All provider accounts in these tests are fake.

New to the code? [docs/architecture.md](docs/architecture.md) shows how a request moves through it and where to make common changes, and [CONTRIBUTING.md](CONTRIBUTING.md) has the rules.

## Licence

Copyright Dark Ice Interactive Pty Ltd. Licensed under the GNU Affero General Public License v3.0 only (AGPL-3.0). See [LICENSE](LICENSE).

You can use, change and self-host Postie freely. If you change it and let other people use your changed version over a network, you must offer them its source under the same licence.

Releases up to and including 0.1.1 were published under the MIT licence and stay under it.
