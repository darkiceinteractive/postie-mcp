# Set up Postie

This is the full walkthrough for getting every Gmail and Microsoft mailbox you have into your AI client through one connector. First setup takes about half an hour, and most of it is in the Google console. Do the parts in order.

<p align="center"><img src="images/postie-octopus.jpg" alt="The Postie octopus at a sorting desk, pulling mail from several pigeonholes into one inbox" width="700"></p>

## What you end up with

- A small server running in your own Cloudflare account, at an address ending in `.workers.dev`.
- An accounts page at that address, where you add mailboxes and choose what your AI may do in each one.
- One connector that covers every mailbox you add, now and later.

## Before you start

- A Cloudflare account. It is free to create at [dash.cloudflare.com/sign-up](https://dash.cloudflare.com/sign-up) and the free Workers plan is enough for a few mailboxes.
- A GitHub account for the Deploy button, or Node.js 22.12 or newer for the command.
- A Google account to own a free Google Cloud project. This is needed even if most of your mailboxes are Microsoft, as you sign in to your server with a Google address.
- About half an hour.

Wherever you see `<your address>`, use the address of your server, for example `https://postie.<your-subdomain>.workers.dev`.

## Part 1: Deploy it

Use the button or the command. Both put the same server in your own Cloudflare account.

### With the button

No terminal needed.

1. Open [github.com/darkiceinteractive/postie-mcp](https://github.com/darkiceinteractive/postie-mcp) and choose **Deploy to Cloudflare**.

   <img src="images/deploy-button.png" alt="The Postie repository on GitHub with the Deploy to Cloudflare button under the octopus picture" width="600">

2. Sign in to Cloudflare and GitHub when asked. Cloudflare copies the repository into your GitHub account, creates what the server needs (a Worker, a Durable Object for your settings and encrypted tokens, and a KV namespace for client sign-ins) and deploys it to your Cloudflare account.
3. The form asks for one value, `SETUP_CODE`. Make up a passphrase of 12 characters or more and keep it, as you type it once in Part 3. Leave the other fields as they are.

   <img src="images/deploy-form.png" alt="The Cloudflare form, with the project name, the KV namespace and the SETUP_CODE field" width="450">

4. Choose **Deploy**. When it finishes, open your server address. It ends in `.workers.dev`.

### With the command

```bash
npx postie-mcp
```

It will:

1. Check you're signed in to Cloudflare, and offer to sign you in.
2. Deploy the server and print its address.
3. Walk you through the Google console steps in Part 2, with your exact values.
4. Ask for the Google Client ID and secret and your owner address, and store them as Worker secrets.
5. Check the server is answering.
6. Show you how to connect your AI client, then open the accounts page.

Follow it through Part 2, then carry on from step 2 of Part 3. To have a coding agent run it for you, use the prompt in the [README](../README.md#quick-start). Every command is in the [command reference](cli.md).

## Part 2: The Google console

These steps are shown with the exact values for your address: on your server's first page if you used the button, each with a Copy button, or in the terminal if you used the command. Do them in this order, as Google will not let you skip ahead.

<img src="images/setup-light.png" alt="The first-run setup page, with numbered Google console steps and Copy buttons" width="600">

1. **Create a project and turn on the Gmail API.** In the [Google Cloud console](https://console.cloud.google.com/), create a project, then go to APIs and Services, Library, find the Gmail API and choose Enable.
2. **Get started with Google Auth Platform.** Give the app any plain name, set the audience to External, and use your own email address for the support and contact emails.
3. **Fill in Branding.** Set all 3 of these, as Google will not let you publish the app without them:
   - Application home page: `<your address>`
   - Privacy policy link: `<your address>/privacy`
   - Authorised domain: `<your-subdomain>.workers.dev`
4. **Publish the app.** Under Audience choose Publish app, then Confirm. The status should read "In production". If it is left in Testing, Google expires every sign-in after 7 days.
5. **Add the scopes.** Under Data Access choose Add or remove scopes and paste the list you were shown. If you want the Settings switch (filters and send-as), add `https://www.googleapis.com/auth/gmail.settings.basic` as well. A "verification required" notice appears. For your own use you do not need to submit for verification.
6. **Create the client.** Under Clients choose Create client, set the type to Web application, and add 2 authorised redirect URIs:
   - `<your address>/login/callback`
   - `<your address>/google/callback`

   Google then shows the Client ID and the Client secret. The secret is shown once, so copy both before you leave the page.

## Part 3: Finish setup and add mailboxes

1. Go back to your server address. Paste the Client ID and secret, the Google address you will sign in with (the owner address), and your setup code.
2. Sign in with the owner address.
3. Choose **Add an account** (it reads **Add a Google account** once you have one) and sign in to the mailbox. If you want the Settings switch for it, tick "Also ask Google for filter and send-as access" first. Google shows "Google hasn't verified this app", which is expected as it is your own app. Choose Advanced, then continue, and tick every permission.
4. Give the mailbox a short name, such as `personal` or `work`. This is the name you use when you talk to your AI.
5. Repeat for each Gmail or Google Workspace mailbox.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="images/accounts-dark.png">
  <img alt="The accounts page, with linked mailboxes, a switch for each permission, and panels to add Google and Microsoft accounts" src="images/accounts-light.png" width="700">
</picture>

Each mailbox has its own switches:

| Switch | What it allows | Default |
|---|---|---|
| Read | Search, check for new mail, open threads, attachments, labels | on |
| Organise | Archive, mark read, star, label, trash | on |
| Draft | Write, reply and forward as drafts | on |
| Send | Send a draft you have reviewed | off |
| Settings | Filters or inbox rules, send-as | off |

To create filters or rules, and for all Settings tools on Google, Postie also needs an extra permission. To give it to a mailbox you've already linked, tick the box under **Add a Google account** or **Add a Microsoft account** and add the mailbox again.

Choose **Tools** on an account to switch single tools on or off. The [tool reference](tools.md) says what each one does.

Mail leaves only as a draft that is then sent, and only for mailboxes where you switched Send on.

## Part 4: Microsoft mailboxes (optional)

Outlook.com, Hotmail and Microsoft 365 work or school mailboxes sit next to your Gmail accounts in the same connector. You register one app in Microsoft Entra, once.

1. In the [Microsoft Entra admin center](https://entra.microsoft.com/), go to App registrations, then New registration. Use any plain name and set:
   - Supported account types: Accounts in any organizational directory and personal Microsoft accounts
   - Redirect URI (Web): `<your address>/microsoft/callback`
2. Copy the Application (client) ID from the Overview page. Open Certificates and secrets, choose New client secret, and copy its Value (not the Secret ID). Microsoft shows it once.
3. Under API permissions, add these Microsoft Graph delegated permissions: `openid email offline_access User.Read Mail.ReadWrite Mail.Send MailboxSettings.Read`. Add `MailboxSettings.ReadWrite` as well if you want the Settings switch, or want your AI to create new labels.
4. On your accounts page, paste the client ID and secret value under **Add a Microsoft account**, then add each mailbox. If you added `MailboxSettings.ReadWrite`, tick "Also ask Microsoft for inbox rule access" first.

A personal Microsoft account needs a Microsoft Entra tenant to register the app, and a free Azure account creates one. A work organisation may require its administrator to approve the app first.

## Part 5: Connect your AI client

The connector address is your server address with `/mcp` on the end. The accounts page shows it with a Copy button.

**claude.ai and Claude Desktop**

1. Open Customize, then Connectors.
2. Choose Add, then Add custom connector.
3. Enter the connector address and choose Continue. Check the name, then choose Add.
4. Choose Connect and sign in with the owner address.

**Claude Code**

```bash
claude mcp add --transport http --scope user postie <your address>/mcp
```

Then run `/mcp` in Claude Code and authenticate.

**ChatGPT, Codex, Gemini and others**

The steps for each one are in the [client guide](clients.md).

`npx postie-mcp connect --url <your address>` lists each AI tool it finds on this computer, command line tools and, on a Mac, apps in the Applications folder, with the command or the steps to connect it. It only prints them, so nothing is run or changed until you do it.

## Part 6: Check it

Start a new chat and ask:

- "Which accounts do I have linked?"
- "What came in today across all my inboxes?"
- "Find the invoice from Acme in work."
- "Draft a reply to that from personal."

Results say which account each message came from. To add another mailbox later, open your server address and add it. It is available straight away and there is nothing to change in your AI client.

## If something goes wrong

| What you see | What to do |
|---|---|
| "Google hasn't verified this app" | Expected, as it is your own app. Choose Advanced, then continue. |
| `redirect_uri_mismatch` | A redirect URI does not match your address exactly. Check both in the Google client. |
| Publish app is greyed out | Fill in all 3 Branding fields first. |
| A mailbox shows "Sign in again" after about a week | The Google app is still in Testing. Publish it, then add the mailbox again. |
| A mailbox shows "Needs permissions" | A box was left unticked on the consent screen. Add it again and tick them all. |
| A work account is refused | The organisation's administrator has to allow your Google or Entra app. |
| A tool is missing, such as sending | Switch it on for at least one mailbox, then start a new chat. |

More in [troubleshooting](troubleshooting.md). Still stuck? [Open an issue](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=bug_report.yml) with what you did and what you saw, and leave out email addresses, tokens and secrets.

## Updating later

Update the same way you set up. If you used the command, run `npx postie-mcp@latest`, with the same `--name` if you gave one. If you used the button, bring the latest version of this repository into your copy on GitHub, and Cloudflare redeploys it. Your settings and linked mailboxes stay either way. Don't run the command against a server you set up with the button: it keeps its own encryption key, and the installer refuses to replace it.

## Next

- [Add the skills](../README.md#skills) for triage, replies, follow-ups, receipts and a morning digest.
- [Set up new mail events](events.md).
