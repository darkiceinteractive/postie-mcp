# Postie

Use every Gmail and Microsoft mail account you have in Claude, personal and work, through one connector. Set up with one click, or one command.

[![Deploy to Cloudflare](https://deploy.workers.cloudflare.com/button)](https://deploy.workers.cloudflare.com/?url=https://github.com/darkiceinteractive/postie)

```bash
npx postie-mcp
```

Claude's Gmail connector takes one Google account, and it can't be added twice. Postie is a small server you run yourself that sits between Claude and your mail. You connect it once, then link as many Gmail, Google Workspace, Outlook.com or Microsoft 365 accounts as you like and choose what Claude may do in each one.

## What you get

- One connector for claude.ai, Claude Desktop, Claude Code and other MCP clients.
- A page to add and remove accounts, give each a short name, pick a default and check each one is working.
- Switches per account for what Claude can do: Read, Organise, Draft, Send, Settings. Send is off until you turn it on.
- Search one account by name, or all of them at once. Results say which account each came from.
- Your own server, your own Google app (and Microsoft app, if you add Microsoft mailboxes), your own tokens. Nothing goes through anyone else.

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

Run the same command again any time to update your copy. It keeps your settings and linked accounts.

The steps that are yours: signing in to Cloudflare, the Google console clicks, signing in to each mailbox. The full walkthrough is in the [setup guide](site/guide.html).

### Let a coding agent drive it

Paste this into Claude Code or another coding agent:

```text
Set up Postie for me. Run `npx postie-mcp check` and follow each next_action it prints (the subcommands check, deploy, google-steps, secrets, verify and connect all print JSON). Stop for anything I must do by hand, such as the Cloudflare login, Google console clicks and sign-ins, and tell me exactly what to click. Ask me before you deploy. Never print the Google client secret.
```

## Add Microsoft mailboxes

Optional. Outlook.com, Hotmail and Microsoft 365 work or school mailboxes go in the same connector as your Gmail accounts. You still sign in to the server with your Google owner address.

1. In the Microsoft Entra admin center, register an app for "Accounts in any organizational directory and personal Microsoft accounts", with a Web redirect URI of `https://<your-address>/microsoft/callback`.
2. Make a client secret and add the Microsoft Graph delegated permissions `openid email offline_access User.Read Mail.ReadWrite Mail.Send MailboxSettings.Read` (plus `MailboxSettings.ReadWrite` for the Settings tools).
3. Sign in to your server and paste the client ID and secret value under **Add a Microsoft account**. Then add each mailbox.

The account page shows these steps with your exact values and Copy buttons, and `npx postie-mcp microsoft-steps --url https://<your-address>` prints them. To keep the app as server secrets instead, set `MICROSOFT_CLIENT_ID` and `MICROSOFT_CLIENT_SECRET`.

On Microsoft accounts, threads are Outlook conversations, labels are categories, archive moves mail to the Archive folder, star is a flag, and filters are inbox rules. `list_send_as` is Gmail only.

## Connect Claude

Your connector address is your server address plus `/mcp`.

- Claude Code: `claude mcp add --transport http postie https://<your-address>/mcp`, then run `/mcp` and authenticate.
- claude.ai and Claude Desktop: Customize, Connectors, Add, Add custom connector. Give it a name and that address, Continue, Add, then Connect and sign in with your owner address.
- Codex: `codex mcp add postie --url https://<your-address>/mcp`, then `codex mcp login postie`.

Then open the account page at your server address and add each mailbox.

## What Claude can do

| Group | Tools | Default |
|---|---|---|
| Read | `list_accounts`, `search`, `get_thread`, `get_attachment`, `list_labels` | on |
| Organise | `archive`, `mark_read`, `star`, `modify_labels`, `create_label`, `trash`, `untrash` | on |
| Draft | `create_draft`, `reply_draft`, `forward_draft`, `update_draft`, `delete_draft` | on |
| Send | `send_draft` | off |
| Settings | `list_filters`, `create_filter`, `list_send_as` | off |
| Accounts | `add_account` (returns the link to the account page) | on |

Every tool takes an `account`: a short name, an address, or `all` for search. There is no direct send tool. Mail leaves only as a draft that is then sent, and only for accounts where you switched Send on. The switches are enforced on the server, so a tool that is off for every account isn't offered to the model at all.

Quick commands, where the client supports MCP prompts: `accounts`, `inbox`, `find`, `add-account`.

## Where your mail goes

Nowhere new. The server runs in your Cloudflare account and talks to Google with your own Google app. Refresh tokens are encrypted with a key only your Worker holds and stored in your account. Mail is fetched when Claude asks for it and passed straight through. Only the owner addresses you set can sign in. Removing a Google account deletes its token and revokes it at Google. Removing a Microsoft account deletes its token; Microsoft gives an app no way to revoke its own access, so also remove the app in your Microsoft account's app permissions.

See [SECURITY.md](SECURITY.md) for how to report a problem.

## Limits worth knowing

- Google shows a "Google hasn't verified this app" warning when you add a mailbox. It's your own app: choose Advanced, then continue. An unverified app can be used by up to 100 Google accounts.
- The Google app must be published to "In production". Left in Testing, Google expires every sign-in after 7 days.
- On the free Workers plan a search across all accounts returns fewer results per account as you add accounts, because a request may make 50 outgoing calls. Searching one account by name is unaffected. On the paid plan, set the `SUBREQUEST_BUDGET` variable higher.
- A Workspace administrator can block unverified apps. If a work account is refused, the administrator has to allow the app.
- A Microsoft 365 organisation may require its administrator to approve your Entra app before its mailboxes can be added. Entra client secrets expire (24 months at most); add a new one on the account page before then.
- Search on a Microsoft account uses Outlook search. Gmail's `is:`, `in:`, `label:`, `newer_than:`, `older_than:`, `after:` and `before:` are applied as filters; other Gmail operators may match differently.

## Other ways to run it

There is a `Dockerfile` that runs the same server on your own machine with `workerd`. It is experimental. You need a public HTTPS address for claude.ai to reach it.

## Is there something better?

I looked before building this and didn't find a tool that handled personal and work Gmail accounts together, with a page to manage them, that also works in claude.ai. If there's something more mature, [tell me](https://github.com/darkiceinteractive/postie/issues) and I'll point people to it.

## Planned

Telling Claude when new mail arrives, Calendar, and more mail providers. Pull requests are welcome: see [CONTRIBUTING.md](CONTRIBUTING.md).

## Development

```bash
npm install
```

```bash
npm run check
```

`npm run check` runs the type check, the server tests against a fake Google and a fake Microsoft Graph, and the installer tests. Nothing in the tests touches a real mailbox.

## Licence

MIT. See [LICENSE](LICENSE).
