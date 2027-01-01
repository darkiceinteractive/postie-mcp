# Set up Postie

This walkthrough starts with Mail. The [handbook](handbook.md) covers the nine areas, provider differences, troubleshooting and updates. The Deploy button and unversioned installer follow the public project and package respectively.

<p align="center"><img src="images/postie-mailbox.jpg" alt="The Postie mailbox with its flag up, and eight air tubes delivering an envelope, a calendar, a parcel, an address book, a document, a task list, a spreadsheet and a chat bubble" width="700"></p>

## What you end up with

- A small server running in your own Cloudflare account, at an address ending in `.workers.dev`.
- An accounts page at that address, where you add mailboxes and choose what your MCP client may do in each one.
- A single connector that covers all the mailboxes you add, now and later.

## Before you start

- A Cloudflare account. It is free to create at [dash.cloudflare.com/sign-up](https://dash.cloudflare.com/sign-up) and the free Workers plan is enough for a few mailboxes.
- A GitHub account, for the Deploy button.
- A Google account to own a free Google Cloud project. This is needed even if most of your mailboxes are Microsoft or Zoho, as you sign in to your server with a Google address.
- About half an hour.

Wherever you see `<your address>`, use the address of your server, for example `https://postie.<your-subdomain>.workers.dev`.

## Part 1: Deploy it

No terminal needed.

1. Open [github.com/darkiceinteractive/postie-mcp](https://github.com/darkiceinteractive/postie-mcp) and choose **Deploy to Cloudflare**.

   <img src="images/deploy-button.png" alt="The Deploy to Cloudflare button" width="300">

2. Sign in to Cloudflare and GitHub when asked. Cloudflare copies the repository into your GitHub account and deploys it to your Cloudflare account.
3. The form asks for one value, `SETUP_CODE`. Make up a passphrase of 12 characters or more and keep it, as you type it once in Part 3. Leave the other fields as they are.

   <img src="images/deploy-form.png" alt="The Cloudflare form, with the project name, the KV namespace and the SETUP_CODE field" width="450">

4. Choose **Deploy**. When it finishes, open your server address. It ends in `.workers.dev`.

If you would rather use a terminal, `npx postie-mcp` does the same job and walks you through the rest. It needs Node.js 22.12 or newer.

## Part 2: The Google console

Your server's first page shows these steps with the exact values for your address, each with a Copy button. Do them in this order, as Google will not let you skip ahead.

<img src="images/setup-light.png" alt="The first-run setup page, with numbered Google console steps and Copy buttons" width="600">

1. **Create a project and turn on the Gmail API.** In the [Google Cloud console](https://console.cloud.google.com/), create a project, then go to APIs and Services, Library, find the Gmail API and choose Enable. For Calendar, Files, Contacts or Tasks, enable the Google Calendar API, Google Drive API, People API or Tasks API respectively in the same project.
2. **Get started with Google Auth Platform.** Give the app any plain name, set the audience to External, and use your own email address for the support and contact emails.
3. **Fill in Branding.** Set all 3 of these, as Google will not let you publish the app without them:
   - Application home page: `<your address>`
   - Privacy policy link: `<your address>/privacy`
   - Authorised domain: `<your-subdomain>.workers.dev`
4. **Publish the app.** Under Audience choose Publish app, then Confirm. The status should read "In production". If it is left in Testing, Google expires every sign-in after 7 days.
5. **Add the scopes.** Under Data Access choose Add or remove scopes and paste the list from the setup page. Add the optional `https://www.googleapis.com/auth/drive` scope too if you want the Files service. A "verification required" notice appears. For your own use you do not need to submit for verification.
6. **Create the client.** Under Clients choose Create client, set the type to Web application, and add 2 authorised redirect URIs:
   - `<your address>/login/callback`
   - `<your address>/google/callback`

   Google then shows the Client ID and the Client secret. The secret is shown once, so copy both before you leave the page.

## Part 3: Finish setup and add mailboxes

1. Go back to your server address. Paste the Client ID and secret, the Google address you will sign in with (the owner address), and your setup code.
2. Sign in with the owner address.
3. Choose **Add an account**, then **Google**, pick what Postie may use, and sign in to the mailbox. Google shows "Google hasn't verified this app", which is expected as it is your own app. Choose Advanced, then continue, and tick every permission.
4. Give the mailbox a short name, such as `personal` or `work`. Use this name to select the mailbox in your client.
5. Repeat for each Gmail or Google Workspace mailbox.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="images/accounts-dark.png">
  <img alt="The accounts page, with 5 linked accounts from Google, Microsoft and Zoho, an icon for each area they can use, and a button to add another account" src="images/accounts-light.png" width="700">
</picture>

Each mailbox has its own switches:

| Switch | What it allows | Default |
|---|---|---|
| Read | Search, open threads, attachments, labels | on |
| Organise | Archive, mark read, star, label, trash | on |
| Draft | Write, reply and forward as drafts | on |
| Send | Send a draft you have reviewed | off |
| Settings | Filters or inbox rules, send-as | off |
| Calendar | List calendars and events, open one event, find free time | on |
| Calendar changes | Create, change and delete events. Events with guests also need Invites | off |
| Invites | Create, change or delete events that have guests, change or delete events someone else organises, and answer invitations | off |
| Files | Search, list, open and read files in Google Drive, OneDrive or Zoho WorkDrive | on |
| File changes | Make folders, upload, rename, move and trash files | on |
| Share | Share a file with people by email, or file something into a folder that others can see | off |
| Contacts | Search and read contacts, list contact groups | on |
| Contact changes | Create and update contacts, save a suggested contact | on |
| Delete contacts | Delete a contact | off |
| Tasks | List task lists, list and read tasks | on |
| Task changes | Create, update and complete tasks, create and rename task lists | on |
| Delete tasks | Delete a task or a task list | off |
| Docs read, Docs edit | Read, export, create and append document text where supported | on |
| Docs replace | Replace text in supported documents | off |
| Sheets, Sheet changes | Read, export, create and append rows | on |
| Replace cells | Overwrite a rectangular range | off |
| Slides, Slide changes | Read, export, create and append slides where supported | on |
| Replace slide text | Replace text on a slide | off |
| Chat | Read spaces and messages | on |
| Send chat messages | Post messages and replies | off |

Files, File changes and Share need the Files service below. Without it an account keeps working for mail and the file tools are refused with a message saying what is missing. There is no tool that deletes a file for good: trash goes to the provider's own trash or recycle bin, and you can restore it there.

The three contact switches work only once the account has been given the Contacts service, and the three task switches only once it has been given the Tasks service (see below). Without it, contact tools are refused with a message that says which permission is missing.

On Zoho accounts, Settings allows sender address lookup. Filters are unavailable.

Mail leaves only as a draft that is then sent, and only for mailboxes where you switched Send on.

The three calendar switches only matter for a mailbox that was given the Calendar service (see below). Turn on Calendar changes to create, edit or delete events. Re-linking preserves the saved switches. Anything that invites other people, changes an event someone else organises or answers an invitation stays off until you switch Invites on for that mailbox.

### Services and permissions

A service is a named bundle of extra permissions at the provider:

| Service | Google | Microsoft | Needed for |
|---|---|---|---|
| Mail settings | `gmail.settings.basic` | `MailboxSettings.ReadWrite` | The Settings tools |
| Calendar | `calendar.readonly`, `calendar.events` | `Calendars.Read`, `Calendars.ReadWrite` | The calendar tools |
| Files | `drive` (Drive API must be enabled in your project) | `Files.ReadWrite` | Files, File changes and Share tools |
| Contacts | `contacts`, `contacts.other.readonly` | `Contacts.ReadWrite`, `People.Read` | Contact tools, including suggested contacts |
| Tasks | `tasks` | `Tasks.ReadWrite` | Task tools |
| Docs | `documents.readonly`, `documents`, `drive.readonly` | `Files.Read` and `Files.ReadWrite` for changes | Docs and Word |
| Sheets | `spreadsheets.readonly`, `spreadsheets`, `drive.readonly` | `Files.Read`, `Files.ReadWrite` | Sheets and Excel |
| Slides | `presentations.readonly`, `presentations`, `drive.readonly` | `Files.Read` and `Files.ReadWrite` for changes | Slides and PowerPoint |
| Chat | `chat.spaces.readonly`, `chat.messages.readonly`, optional `chat.messages.create` | `Chat.Read`, optional `ChatMessage.Send` | Chat and Teams |
| Teams channels | N/A | `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `ChannelMessage.Read.All`, optional `ChannelMessage.Send` | Teams channels |

Enable the Google Docs, Sheets, Slides and Chat APIs for the selected areas. Enable Drive for Office exports. Include the matching delegated Microsoft permissions when setting up Entra. Check [provider coverage](provider-coverage.md) before using personal accounts or changing existing files.

Word and PowerPoint use `Files.Read` for reading. Creating or editing files needs `Files.ReadWrite`, which other OneDrive features may already have requested. Docs edit and Slide changes control creation and appending. Text replacement has separate switches that default to off.

Calendar is never asked for unless you tick it. A mailbox linked without it stays fully working for mail, and the calendar tools are refused for it with a message saying the permission is missing.

Files requires the full Files grant for reads as well as changes. A read-only permission from Docs, Sheets or Slides does not enable Files. The same rule applies to workbook reads and document exports when their own area needs permission. Microsoft’s `Files.ReadWrite` can fully grant several areas at once. Use the account switches to limit access. On Google, `drive` is a restricted scope. Your own unverified app can use it for your own accounts, as it does Gmail, with the 100-user cap. Microsoft's `Files.ReadWrite` covers the account's own OneDrive; it does not reach files other people shared with the account.

The "other" and People permissions are only used to find people you have written to but not saved. Read-only contacts permissions (`contacts.readonly`, `Contacts.Read`) are enough for searching and reading, but not for changes. Read-only task permissions (`tasks.readonly`, `Tasks.Read`) are enough for listing and reading tasks, but not for changes. You can give a service in two ways:

- Tick it on the **Access** step of **Add an account** before you sign in. For Zoho, link the account first so Postie can check which services are available in that data centre.
- On an existing mailbox, open its **Permissions** panel and press **Allow** next to the service. You sign in again to that same mailbox, and it keeps every permission it already had, its name and its switches.

To ask for several services at once, use **Request permissions** beside the row of area icons on the account.

The row shows small icons, one for each installed area, always in the same order: Mail, Calendar, Files, Contacts, Tasks, Docs, Sheets, Slides and Chat. A filled icon means the area is on. A plain outline means it is allowed but every switch for it is off. A grey icon with a dashed outline means it needs permission. A faint icon means it is not available for that account.

Beside the icons, **Request permissions** shows how many areas need permission. It opens a pop-up for that one account with every permission that can be asked for as a tick box. Areas that need permission start ticked. Add-ons such as Mail settings start unticked, and ticking one also ticks its area when that area still needs permission. Unticking the area unticks its add-ons. Use **Select all** or **Clear**, then **Continue to Google**, **Continue to Microsoft** or **Continue to Zoho**. Postie sends one permission request for everything ticked. Nothing already allowed is removed, and you can still leave things out on the provider's own screen. When you return, the page says "Permissions updated for" and the account's short name. The per-area **Allow** button in the Areas panel still works.

If you sign in with a different mailbox than the one you pressed Allow on, nothing is saved and the page says so.

To withdraw a service, switch the tools off on the accounts page, or remove the mailbox and add it again without that tick. Postie does not drop a permission at the provider by itself.

## Part 4: Microsoft mailboxes (optional)

Outlook.com, Hotmail and Microsoft 365 work or school mailboxes sit next to your Gmail accounts in the same connector. You register one app in Microsoft Entra, once.

1. In the [Microsoft Entra admin center](https://entra.microsoft.com/), go to App registrations, then New registration. Use any plain name and set:
   - Supported account types: Accounts in any organizational directory and personal Microsoft accounts
   - Redirect URI (Web): `<your address>/microsoft/callback`
2. Copy the Application (client) ID from the Overview page. Open Certificates and secrets, choose New client secret, and copy its Value (not the Secret ID). Microsoft shows it once.
3. Under API permissions, add these Microsoft Graph delegated permissions: `openid email offline_access User.Read Mail.ReadWrite Mail.Send MailboxSettings.Read`. Add `MailboxSettings.ReadWrite` for Mail settings, `Calendars.Read Calendars.ReadWrite` for Calendar, `Files.ReadWrite` for Files, `Contacts.ReadWrite People.Read` for Contacts, and `Tasks.ReadWrite` for Tasks.
4. On your accounts page, choose **Add an account**, then **Microsoft**. The steps walk through the app setup above and end with a form for the client ID and secret value. Then add each mailbox the same way.

A personal Microsoft account needs a Microsoft Entra tenant to register the app, and a free Azure account creates one. A work organisation may require its administrator to approve the app first.

## Part 5: Zoho mailboxes (optional)

Zoho Mail mailboxes sit next to your Gmail and Outlook accounts in the same connector. You register one client in the Zoho API Console, once.

1. In the [Zoho API Console](https://api-console.zoho.com/), choose Add Client, then Server-based Applications. Use any plain name and set:
   - Homepage URL: `<your address>`
   - Authorized Redirect URIs: `<your address>/zoho/callback`
2. Copy the Client ID and Client Secret from the client's Client Secret tab.
3. Open the client's Settings tab, tick "use the same OAuth credentials for all data centers", and turn on the US data centre (zoho.com) plus any region where your mailboxes live. Sign-in always starts at zoho.com.
4. On your accounts page, choose **Add an account**, then **Zoho**. The steps end with a form for the client ID and secret. Then add each mailbox the same way and approve the permissions.

Without Mail, linking asks for `ZohoMail.accounts.READ` and `ZohoMail.folders.READ`. With Mail, Postie also asks for `ZohoMail.tags.READ`, `ZohoMail.tags.CREATE`, `ZohoMail.messages.READ`, `ZohoMail.messages.UPDATE`, `ZohoMail.messages.CREATE` and `ZohoMail.messages.DELETE`. It reads the mailbox's data centre from Zoho when you sign in. Supported regions are the US, EU, India, Australia, Japan, Canada, Saudi Arabia and the UAE.

To add permissions, open the linked account, choose the area and select **Allow**, or use **Request permissions** to ask for several at once. Each request includes the permissions the account already holds. Leave every optional service off to use Mail on its own. [Provider coverage](provider-coverage.md) lists limits by area.

| Optional area | Reading | Additional permissions for changes |
| --- | --- | --- |
| Calendar | `ZohoCalendar.calendar.READ`, `ZohoCalendar.event.READ`, optional `ZohoCalendar.freebusy.READ` | `ZohoCalendar.event.CREATE`, `.UPDATE` and `.DELETE`. Updates, deletion and responses also need `ZohoCalendar.event.READ` and the Invites switch. Repeating events are refused. |
| Contacts | `zohocontacts.contactapi.READ` | `zohocontacts.contactapi.CREATE` and `.DELETE`. Edit Zoho contacts separately requests `.UPDATE`. Avoid simultaneous edits in other apps. |
| Tasks | `ZohoMail.tasks.READ` | `ZohoMail.tasks.CREATE`, `.UPDATE` and `.DELETE` |
| WorkDrive | `WorkDrive.files.READ`, `WorkDrive.users.READ`, `WorkDrive.team.READ`. Search adds `ZohoSearch.securesearch.READ` and download adds `ZohoFiles.files.READ`. | `WorkDrive.files.CREATE`, `.UPDATE` and separate `WorkDrive.files.sharing.CREATE` |
| Writer | `ZohoWriter.documentEditor.ALL`, `WorkDrive.files.ALL`, `WorkDrive.organization.ALL`, `WorkDrive.workspace.ALL` | The same broad permissions cover creation. Turn off Docs edit to prevent creation in Postie. |
| Sheet | `ZohoSheet.dataAPI.READ` | `ZohoSheet.dataAPI.UPDATE` |
| Show | `ZohoShow.showdocslist.READ` | `ZohoShow.showdocslist.CREATE` |
| Cliq | `ZohoCliq.Chats.READ`, `ZohoCliq.Messages.READ` | `ZohoCliq.Webhooks.CREATE` plus the Send chat messages switch |

Calendar and Contacts are limited to US and Australian accounts. Cliq excludes UAE accounts. Writer consent alone does not enable WorkDrive file operations in Postie.

WorkDrive lists **My Folders** when one team is available. For multiple teams, supply a folder ID. Sharing results cover recognised direct users only. They can omit inherited, team and link access. Filing into a folder outside your own My Folders needs the Share switch. For calendar reads, supply a time range with offsets. When an all-day event lacks time zone information, omit the calendar ID to let Postie look up the calendar's time zone.

### Zoho Mail behaviour

- Threads are Zoho conversations. A message that is not in a conversation is its own thread.
- Labels are Zoho tags. Archive moves mail to the Archive folder, star is the important flag, and trash moves mail to Trash.
- `list_send_as` returns configured addresses with their enabled and verification states. `list_filters` and `create_filter` are unavailable.
- Search uses Zoho's search. Free text is searched anywhere in the message, and an `OR` query is refused. So are Gmail operators that Zoho cannot apply, such as `larger:` and `filename:`.
- `reply_draft` goes to the people you wrote to when the latest message is your own. Mail that a website form sent from your own address is answered at the visitor's Reply-To address. When that cannot be told from mail you sent, the result names whoever is not on the reply. Messages in Spam or Trash are passed over, unless the whole conversation is there.
- `update_draft` makes a new draft with your changes and deletes the old one, so the draft has a new id afterwards. Zoho can't edit a draft in place.
- `send_draft` sends a copy of the draft and then deletes the draft, as Zoho can't send an existing draft. If the send fails, the draft stays. If it is sent but the delete fails, the result says so, the draft is still there, and Postie refuses to send it again. If the answer is lost, the result says the mail may have been sent. Check Sent before trying again.
- `update_draft` and `send_draft` refuse a draft with an image inside the text, or with an attachment over 1,000,000 bytes. Finish that draft in Zoho Mail.
- `forward_draft` makes a new draft that quotes the original and carries its attachments. Files over 1,000,000 bytes are left off and named.
- Zoho adds `X-Mailer: Zoho Mail` and `User-Agent: Zoho Mail` headers to mail sent from a Zoho account. Postie can't remove them.

`npx postie-mcp zoho-steps --url <your address>` prints these steps with your values filled in.

## Part 6: Connect a client

The combined connector address is your server address with `/mcp` on the end. The accounts page shows it with a Copy button. Postie also offers `/mcp/smart` for discovery and individual addresses such as `/mcp/sheets`. These share a single authorisation across the installation. See [the tool reference](tools.md) for each address.

**Web and desktop apps**

1. Open your app's connector or MCP settings.
2. Add a custom connector or remote MCP server using HTTP.
3. Name it `Postie`, paste the connector address and save it.
4. Connect and sign in with the owner address.

**Command line clients and app-specific steps**

`npx postie-mcp connect --url <your address>` checks for supported command line clients and, on a Mac, apps in the Applications folder. It prints connection instructions and leaves your client settings unchanged.

Find your client in `clients`. Run its `add_command` followed by its `login_command` if supplied. If there is no add command, follow the `manual_steps` before running the login command. Complete any remaining steps in the client and sign in with the owner address.

## Part 7: Check it

Start a new chat and ask:

- "Which accounts do I have linked?"
- "What came in today across all my inboxes?"
- "Find the invoice from Acme in work."
- "Draft a reply to that from personal."

Results say which account each message came from. To add another mailbox later, open your server address and add it. The existing connector picks it up automatically.

## If something goes wrong

| What you see | What to do |
|---|---|
| "Google hasn't verified this app" | Expected, as it is your own app. Choose Advanced, then continue. |
| `redirect_uri_mismatch` | A redirect URI does not match your address exactly. Check both in the Google client. |
| Publish app is greyed out | Fill in all 3 Branding fields first. |
| A mailbox shows "Sign in again" after about a week | The Google app is still in Testing. Publish it, then add the mailbox again. |
| A mailbox shows "Cannot be read" | The server's `TOKEN_KEY` changed. Restore the previous key, or add the mailbox again. |
| A mailbox shows "Needs permissions" | A box was left unticked on the consent screen. Add it again and tick them all. |
| A work account is refused | The organisation's administrator has to allow your Google or Entra app. |
| Zoho says the redirect URI is invalid | The client must be a Server-based Application, and its redirect URI must be exactly `<your address>/zoho/callback`. |
| A Zoho mailbox is refused as unsupported | Its data centre isn't one of the eight listed in Part 5. |
| A tool is missing or refused | Check the connector area, then the group, tool and provider permissions. Switch changes apply on the next call. |

More in the [README](../README.md#help). Still stuck? [Open an issue](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=bug_report.yml) with what you did and what you saw, and leave out email addresses, tokens and secrets.

## Updating later

If you set the server up in the browser, sync your copy of the repository on GitHub and Cloudflare redeploys it. Your settings and linked mailboxes stay. `npx postie-mcp` and `npx postie-mcp secrets` stop on such a server without setting any secret, because the server keeps its own token key.

For a command-line installation, run `npx postie-mcp@latest` and confirm the existing Worker name. Include every area you want to keep, as areas you leave out are switched off. The guided setup and `deploy --yes` stop before deploying if they cannot check for an existing server, and on a server that was set up in the browser.

Variables you set in the Cloudflare dashboard, such as `PUBLIC_URL` or `SUBREQUEST_BUDGET`, are kept when the server is redeployed. If `POSTIE_AREAS` holds a list of areas, an area added by a later version stays off until you add it to the list.

### Replacing the token key

`TOKEN_KEY` encrypts every saved sign-in. Leave it alone unless you have a reason to replace it. `npx postie-mcp secrets --rotate-token-key` sets a new one. On a server set up in the browser it needs `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET` and `OWNER_EMAILS` in the environment. Afterwards you must link every account again. Microsoft and Zoho app details saved on the accounts page and webhook signing secrets can no longer be read, so enter the details again and have each app subscribe again.
