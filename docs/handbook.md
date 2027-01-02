# Postie handbook

## Start with a test account

The automated checks use synthetic providers. Live provider acceptance is separate. For a local trial from a source checkout, run `npm ci` and `node scripts/research-preview.mjs`. Open `http://127.0.0.1:8791/`. The preview needs ports 8791 and 8792. It uses synthetic Google and Microsoft accounts. Zoho, external delivery, sharing and calendar changes are outside this preview. Stop it with Ctrl+C.

For a separate test installation, check the version before you begin. The wizard starts with Mail. Choose the full set you intend to keep. For a command-line plan, use `node cli/bin.mjs deploy --areas mail,calendar,files` from a source checkout. Without `--yes` it prints the plan and stops. Using an existing Worker name can replace it. Missing areas are disabled. A server with no `POSTIE_AREAS` setting exposes all areas for compatibility. An invalid selection enables none.

Standalone `workerd` reads the same settings from the server environment at startup. Set `POSTIE_AREAS=mail` to offer Mail only. Calendar uses polling by default. To enable calendar push, include Calendar and set `CALENDAR_PUSH=1` with a publicly reachable HTTPS `PUBLIC_URL`. Restart the server after changing the settings.

## Set up the owner

Use a dedicated test server. The command-line wizard sets Worker secrets. For browser setup instead, choose a setup code of at least 12 characters and open your server’s setup page. Register a Google web client with your server address followed by `/login/callback` and `/google/callback`. The scheme, host and path must match exactly. Enter the owner address and credentials through the chosen setup method. Sign in with that owner address even if your linked account will be Microsoft or Zoho.

Enable the relevant APIs in the same Google project. Gmail handles mail, People handles contacts and Drive handles files and some exports. Calendar, Tasks, Docs, Sheets, Slides and Chat each have their own API. Choose Add an account, then Google, and review the permissions requested. Use a distinct alias such as `work` for each account. Never paste a client secret in a chat or issue.

## Link Microsoft or Zoho

For Microsoft, register a web application in Entra with the callback `/microsoft/callback` on your server. Configure delegated permissions for the selected areas. On the accounts page, choose Add an account, then Microsoft, enter the application ID and secret value, then sign in to the intended account. Add the secret's expiry date to be warned on the accounts page and in `postie_status` from 30 days before. Work or school accounts can require administrator approval.

For Zoho, register a server-based application in the Zoho API Console with `/zoho/callback` on your server. In the client's Settings, tick "use the same OAuth credentials for all data centers" and turn on the US data centre (zoho.com) plus every region where you have mailboxes, because sign-in always starts at zoho.com. Enter the client details on the accounts page. Link the account first, then choose Allow for each additional service available in that region. Even without the Mail area, linking needs account and folder read permissions.

## Choose a connector

Add your server address to a client that supports Streamable HTTP. Append `/mcp/smart` for account lookup, saved access status and person search. Use `/mcp/files` for Drive, OneDrive or WorkDrive. The other area addresses end in `/mail`, `/calendar`, `/contacts`, `/tasks`, `/docs`, `/sheets`, `/slides` or `/chat` after `/mcp`. Use `/mcp` or `/mcp/all` to discover all installed tools.

Check the requesting app and redirect address before granting access. The addresses share one authorisation. A client with a valid token can use the other addresses too. To limit access, restrict installed areas, provider permissions and account switches. Switch changes apply on the next call. Use a separate installation if two clients must have different trust boundaries.

## Check permissions and troubleshoot missing tools

Call `list_accounts` with `{}`. If an account is missing, check the owner, alias, Read switch and account lookup switch. Without Mail, open Account lookup to review both switches. Read also controls mail reads if you later restore Mail with existing grants. Check those switches before changing the installed areas.

On the smart or combined connector, try `postie_status` with `{"account":"work","area":"sheets"}`. Use `default` as the account for the one marked as default. This reads saved permissions. Use the account check and a small provider read to verify the live connection.

Each linked account shows a row of small icons, one for each installed area, always in the same order: Mail, Calendar, Files, Contacts, Tasks, Docs, Sheets, Slides and Chat. A filled icon means the area is on. A plain outline means it is allowed but every switch for it is off. A grey icon with a dashed outline means it needs permission. A faint icon means it is not available for that account.

Beside the icons, Request permissions shows how many areas need permission. It opens a pop-up for that one account with every permission that can be asked for as a tick box. Areas that need permission start ticked. Add-ons such as Mail settings start unticked, and ticking one also ticks its area when that area still needs permission. Unticking the area unticks its add-ons. Use Select all or Clear, then Continue to Google, Continue to Microsoft or Continue to Zoho. Postie sends one permission request for everything ticked. Nothing already allowed is removed, and you can still leave things out on the provider's own screen. When you return, the page says "Permissions updated for" and the account's short name. The per-area Allow button in the Areas panel still works.

For `not_installed`, check the full area selection. For `configure_provider` or `link_account`, finish setup on the accounts page. For `permission` or `needs_scopes`, choose Allow, or use Request permissions to ask for several areas at once, and sign in to the same account. For `off`, review the group and individual tool. For `sign_in` or `reauth_needed`, reconnect. For `unreadable`, the saved sign-in cannot be read with the current `TOKEN_KEY`. Restore the previous key, or add the account again. For `unavailable`, check provider, region and account type. For `preview_only`, the local preview deliberately blocks the action.

A 404 can mean a missing area or incorrect path. If the client cached a tool list, reconnect after changing its address. For `redirect_uri_mismatch`, compare both the application registration and server address, including HTTPS. If a tool or Check says `invalid_client`, the provider refused the app's client ID or secret. Check them before linking accounts again. For Microsoft, replace the expired secret under Provider apps, or `MICROSOFT_CLIENT_SECRET` on the server. The accounts then work again without linking. If it says `token_error`, try again in a few minutes. Every tool refuses an argument it does not list, and names it, before anything is read or changed. A partial result or throttle warning means that some records may be missing. Narrow the account, date range or folder before retrying.

## Find someone across accounts

Try `find_person` with `{"name":"John Smith","account":"work"}`. If several people match, repeat with an exact email. The addresses saved on one contact, and contacts that share an address, count as one person. Mail is searched for each of those addresses within the request limit. Limit the request with `"area":"files"` to avoid searching mail or calendars. The combined search checks up to five accounts and twenty logical reads. Indexed file matches can miss words inside a file. Follow an identified result with a specific read. A calendar search window can span up to 31 days.

With several accounts, `find_person` may search only the main contacts folder of each Outlook account. If its coverage notes say some contact folders may not have been searched, use `search_contacts` on that account by name.

## Mail and drafts

Search for a known subject and open the matching thread in its original account. A search result marked `has_draft` holds an unsent draft. Use `create_draft`, `reply_draft` or `forward_draft`, then reopen the draft in the mailbox. Verify the sender, recipients, attachments and text before approving `send_draft`. Send defaults to off. If `send_draft` says the mail may have been sent, check Sent before sending or writing it again. Outlook cannot list send-as identities. Zoho has no filter tools.

`reply_draft` chooses who to answer in the same way on every provider. It takes the newest message that is not a draft and not in Spam, Junk, Trash or Deleted Items, and says so in the result when it passed over a newer one. If that message is your own, the reply goes to the people you wrote to. The exception is mail that a website form sent to you from your own address. That is answered at the visitor's Reply-To address, and the result says so. When such mail cannot be told from mail you sent, the result names whoever is not on the reply. If you were the only person in To, it goes to the people in Cc. If there are none, it goes to the last person who wrote, with a note. With `reply_all`, the other people on the message are copied in. The result lists every recipient. A `recipient_warning` in it says that a Reply-To address sends the reply to someone other than the sender, or that the sender cannot be read.

`forward_draft` leaves attachments off Gmail drafts. Outlook and Zoho Mail drafts carry them, but Zoho leaves off and names any file over 1,000,000 bytes. On Gmail, `update_draft` refuses a draft with an attached or inline file, including an image in a signature. Edit it in Gmail or make a new draft. On Zoho, `update_draft` and `send_draft` refuse a draft with an image inside the text. Finish that one in Zoho Mail.

## Calendars and notifications

Call `list_calendars` with `{"account":"work"}`. Use the calendar ID and explicit time offsets to read events. Calendar changes and Invites start off on new accounts. Re-linking preserves the saved switches. Turn on Calendar changes to create, edit or delete events. Invites controls guest changes, invitation replies, and changes to an event that someone else organises or whose guest list is hidden. On Zoho it also controls every update and deletion. Postie cannot change, delete or answer a repeating Zoho event. Use Zoho Calendar for those. Zoho Calendar and Contacts are available only for US and Australian accounts in this version.

To find a time that suits several accounts, try `find_free_time` with `{"account":"all","start":"2026-12-15T08:00:00+10:00","end":"2026-12-15T18:00:00+10:00","duration_minutes":30}`, or give a list such as `["work","home"]` as the account. The answer is the time free in every account it checked, up to 10, written with the offset of `start`. It reads the main calendar of each Google and Outlook account and every calendar of a Zoho account. If `complete` is false, `not_checked` names the accounts that are switched off, not allowed or past the first 10, and `errors` names those that could not be read. The times are not confirmed for those accounts. Use `calendar_ids` with one account only.

Use `events/poll` on the combined or Calendar connector for `calendar.changed`. Supply an account, calendar ID and fixed window of at most seven days. Save the first cursor and repeat with the same arguments. A change notice means you should read the window again. Changes reversed between polls can be missed. Optional Google and Microsoft push hints are experimental. Zoho uses polling.

For new mail, use `check_new_mail` when your client cannot subscribe. Event clients can poll or use a signed HTTPS webhook. Keep cursors private, deduplicate deliveries by webhook ID and unsubscribe when finished. A provider watch can remain until expiry after local cancellation.

The accounts page lists the webhooks your apps have set up, under Webhooks. Choose Remove to stop one. Disconnect the app as well, or it can set the webhook up again. A webhook whose state starts with Paused carries on by itself once the cause it names is fixed.

## Files and sharing

Start with `search_files` or `list_folder`, then use `get_file` to verify the name, owner and file ID. File changes and Share have separate switches. Moving, uploading or creating a folder inside a folder that others can see needs Share as well. That includes any folder in a Google shared drive, and any WorkDrive folder outside your own My Folders. Confirm the account, target and recipient before sharing. WorkDrive file search, download and sharing can each need an extra grant. WorkDrive does not give the owner of most files; `owned_by_me` is then null, which means not known, so check the owner in WorkDrive. With several teams, supply a known folder ID. A direct-user list may omit inherited, group or link access.

## Contacts and tasks

Use `search_contacts` before creating a contact. Check for duplicates and distinguish a suggestion from a saved record. When you give `update_contact` a new list on Google or Outlook, entries sent back unchanged keep their labels. Zoho has no suggested-contact import. Its Edit Zoho contacts grant is separate. Edit only simple records, avoid concurrent changes and verify the result in the provider. Complex or repeated fields can prevent the edit.

Use `list_task_lists` before `list_tasks`. Check the chosen list before completing a task. Deleting a Google task deletes its subtasks as well. A Microsoft task date or time is left blank, with a note, when the account's time zone cannot be read or recognised. Check it in Microsoft To Do. Zoho personal tasks use dates without a time. Only projects found on scanned tasks are listed. Empty projects may be missing and personal list creation, renaming and deletion are unavailable.

## Docs, Sheets and Slides

Use Files to locate an item, then open it with the right area. For a Google Doc with several tabs, `read_document` lists them. Pass `tab_id` to read another. Images, chips and other items that are not text show as placeholders such as `[image]`. For Word and PowerPoint, read the current revision before replacing text. Edits support limited plain text in small, modern Office files. Avoid concurrent editing. Zoho Writer and Show support creation but cannot replace text in an existing item. Writer needs broad WorkDrive permissions even for reading.

For Sheets, get the workbook, then read a small range such as `{"account":"work","workbook_id":"sample","sheet":"Summary","range":"A1:B4"}`. Replace the example ID and tab name. Excel range operations need work or school storage. Excel appends use a named table. Excel may store text that looks like a number, such as `007` or a phone number, as a number. Read the range back after writing such values. Zoho Sheet can coerce CSV values. Appends start at column A after the last used row of the sheet and require an A1 range plus `zoho_append_sheet_end` set to true. Check that destination before approving. Replace cells is a separate switch.

For a cross-provider copy, read the source, preview the proposed destination and approve the change separately. Verify by reopening the destination and checking the original. A text copy can lose formatting. Copy values without running formulas and leave guests off event copies unless invitations are intended. A retry after a timeout may create a duplicate.

## Chat

List spaces and inspect the intended conversation before sending. Send chat messages is separate from mail Send. Teams requires a supported work or school account. Channels can need additional grants and thread replies apply to channels. Zoho Cliq excludes UAE accounts. Reply only when the thread can be linked to its parent conversation.

## Read the logs

Every tool call writes one line of JSON, always with the same six fields, such as `{"tool":"search","provider":"google","outcome":"ok","duration_ms":412,"provider_calls":3,"error_class":null}`. These lines hold no address, argument, content of an item or words from a provider.

`tool` is the name of the tool, or `unknown` for a name that is not a tool. `provider` is `google`, `microsoft` or `zoho`, or null when the call used no account. `outcome` is `ok`, `partial`, `refused`, `error` or `timeout`. `duration_ms` is the time the call took. `provider_calls` counts the requests sent to the provider, including one for a new access token. `error_class` is a short code for what went wrong, or null.

A call on account `all`, or on a list of accounts, can use several accounts, and so can `find_person`. If they are all with one provider, `provider` names it. If not, it is `multiple`. The outcome is `partial` when some accounts failed and others did not, and `error_class` is then the worst failure: an error before a timeout, and a timeout before a refusal. An account left out because it is switched off does not count as a failure. Once an account must be linked again or cannot be read, its own calls are logged as `refused` and calls on `all` leave it out.

`refused` means that Postie stopped the call and told the client why, for example because a switch is off. `invalid_arguments` and `unknown_tool` are refusals too. `http_503` and codes like it are the provider's answer. `timeout` means that the provider did not answer in time, `network_error` that it could not be reached and `bad_response` that its answer made no sense. `reauth_needed`, `unreadable`, `invalid_client` and `token_error` are explained under "Check permissions and troubleshoot missing tools". A code that ends in `Error`, such as `TypeError`, or `unknown`, is most likely a fault in Postie. Please report it.

On Cloudflare, open Workers & Pages in the dashboard, choose your Worker, then Observability. New lines can take a minute to appear. Filter on any of the fields, such as `outcome` or `provider`. Cloudflare keeps the lines for up to seven days. The free Workers plan accepts 0.5 GB of logs a day for your whole account, counted from 00:00 UTC, and drops anything over that. To watch lines as they arrive, run `npx wrangler tail` followed by the name of your Worker. That view also shows the address of each request, and is not kept. To stop keeping logs, set `enabled` to false under `observability` in `wrangler.jsonc` and deploy again.

On a self-hosted server, the lines go to the standard output of `workerd`. With Docker, read them with `docker logs` followed by the name of your container, and add `-f` to watch. Postie does not store or delete them, so set a size limit in Docker or your log collector if you want one.

Other failures, such as in a webhook round or while an account is being added, write a short line of text that ends in the same kind of code, for example `events failure timeout`. A refused sign-in request writes `sign-in request refused` and its OAuth code, such as `invalid_token`. If the details an app publishes about itself cannot be read when it signs in, which can make the sign-in fail, the log also holds the web address the app gave as its id, and the reason. On a self-hosted server these go to standard error.

## Remove access or upgrade

Turn off a group or tool for an immediate restriction. Granting another service retains the account’s existing permissions. To reduce provider permissions, revoke the app in the provider, remove the account and link it again with the required services. For Microsoft, also remove the grant in the provider’s app permissions. Unsubscribe active notifications and remove unused client connections.

Before upgrading, record the working version, area selection, bindings and switches. Keep the prior package and a protected backup of the state and encryption key. Test the upgrade and rollback on an isolated copy. Confirm the account list, a permitted read, a refused change, restart and token renewal before switching over. After an upgrade from 0.2, look through the Webhooks list on the accounts page and remove any you do not recognise. Last, check the version shown at the bottom of the accounts page. Never use a production account in the local preview.
