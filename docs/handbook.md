# Postie handbook

## Start with a test account

This guide covers 0.3.0. The automated checks use synthetic providers. Live provider acceptance is separate. For a local trial from a source checkout, run `npm ci` and `node scripts/research-preview.mjs`. Open `http://127.0.0.1:8791/`. The preview needs ports 8791 and 8792. It uses synthetic Google and Microsoft accounts. Zoho, external delivery, sharing and calendar changes are outside this preview. Stop it with Ctrl+C.

For a separate test installation, check the version before you begin. The wizard starts with Mail. Choose the full set you intend to keep. For a command-line plan, use `node cli/bin.mjs deploy --areas mail,calendar,files` from a source checkout. Without `--yes` it prints the plan and stops. Using an existing Worker name can replace it. Missing areas are disabled. A server with no `POSTIE_AREAS` setting exposes all areas for compatibility. An invalid selection enables none.

The supplied standalone `workerd.capnp` does not bind `POSTIE_AREAS` or `CALENDAR_PUSH`. It offers all areas subject to account permissions and switches, with calendar polling only. Setting a container environment variable alone will not change this configuration.

## Set up the owner

Use a dedicated test server. The command-line wizard sets Worker secrets. For browser setup instead, choose a setup code of at least 12 characters and open your server’s setup page. Register a Google web client with your server address followed by `/login/callback` and `/google/callback`. The scheme, host and path must match exactly. Enter the owner address and credentials through the chosen setup method. Sign in with that owner address even if your linked account will be Microsoft or Zoho.

Enable the relevant APIs in the same Google project. Gmail handles mail, People handles contacts and Drive handles files and some exports. Calendar, Tasks, Docs, Sheets, Slides and Chat each have their own API. Add a Google account and review the permissions requested. Use a distinct alias such as `work` for each account. Never paste a client secret in a chat or issue.

## Link Microsoft or Zoho

For Microsoft, register a web application in Entra with the callback `/microsoft/callback` on your server. Configure delegated permissions for the selected areas. Under Add a Microsoft account, enter the application ID and secret value, then sign in to the intended account. Work or school accounts can require administrator approval.

For Zoho, register a server-based application in the Zoho API Console with `/zoho/callback` on your server. If you use multiple data centres, enable those regions with the same credentials. Enter the client details on the accounts page. Link the account first, then choose Allow for each additional service available in that region. Even without the Mail area, linking needs account and folder read permissions.

## Choose a connector

Add your server address to a client that supports Streamable HTTP. Append `/mcp/smart` for account lookup, saved access status and person search. Use `/mcp/files` for Drive, OneDrive or WorkDrive. The other area addresses end in `/mail`, `/calendar`, `/contacts`, `/tasks`, `/docs`, `/sheets`, `/slides` or `/chat` after `/mcp`. Use `/mcp` or `/mcp/all` to discover all installed tools.

Check the requesting app and redirect address before granting access. The addresses share one authorisation. A client with a valid token can use the other addresses too. To limit access, restrict installed areas, provider permissions and account switches. Switch changes apply on the next call. Use a separate installation if two clients must have different trust boundaries.

## Check permissions and troubleshoot missing tools

Call `list_accounts` with `{}`. If an account is missing, check the owner, alias, Read switch and account lookup switch. Without Mail, open Account lookup to review both switches. Read also controls mail reads if you later restore Mail with existing grants. Check those switches before changing the installed areas.

On the smart or combined connector, try `postie_status` with `{"account":"work","area":"sheets"}`. This reads saved permissions. Use the account check and a small provider read to verify the live connection.

Each linked account shows a row of small icons, one for each installed area, always in the same order: Mail, Calendar, Files, Contacts, Tasks, Docs, Sheets, Slides and Chat. A filled icon means the area is on. A plain outline means it is allowed but every switch for it is off. A grey icon with a dashed outline means it needs permission. A faint icon means it is not available for that account.

Beside the icons, Request permissions shows how many areas need permission. It opens a pop-up for that one account with every permission that can be asked for as a tick box. Areas that need permission start ticked. Add-ons such as Mail settings start unticked, and ticking one also ticks its area when that area still needs permission. Unticking the area unticks its add-ons. Use Select all or Clear, then Continue to Google, Continue to Microsoft or Continue to Zoho. Postie sends one permission request for everything ticked. Nothing already allowed is removed, and you can still leave things out on the provider's own screen. When you return, the page says "Permissions updated for" and the account's short name. The per-area Allow button in the Areas panel still works.

For `not_installed`, check the full area selection. For `configure_provider` or `link_account`, finish setup on the accounts page. For `permission` or `needs_scopes`, choose Allow, or use Request permissions to ask for several areas at once, and sign in to the same account. For `off`, review the group and individual tool. For `sign_in` or `reauth_needed`, reconnect. For `unavailable`, check provider, region and account type. For `preview_only`, the local preview deliberately blocks the action.

A 404 can mean a missing area or incorrect path. If the client cached a tool list, reconnect after changing its address. For `redirect_uri_mismatch`, compare both the application registration and server address, including HTTPS. A partial result or throttle warning means that some records may be missing. Narrow the account, date range or folder before retrying.

## Find someone across accounts

Try `find_person` with `{"name":"John Smith","account":"work"}`. If several people match, repeat with an exact email. Limit the request with `"area":"files"` to avoid searching mail or calendars. The combined search checks up to five accounts and twenty logical reads. Indexed file matches can miss words inside a file. Follow an identified result with a specific read. A calendar search window can span up to 31 days.

## Mail and drafts

Search for a known subject and open the matching thread in its original account. Use `create_draft`, `reply_draft` or `forward_draft`, then reopen the draft in the mailbox. Verify the sender, recipients, attachments and text before approving `send_draft`. Send defaults to off. If delivery is uncertain, check Sent before retrying. Outlook cannot list send-as identities. Zoho has no filter tools.

## Calendars and notifications

Call `list_calendars` with `{"account":"work"}`. Use the calendar ID and explicit time offsets to read events. Invites controls guest changes and invitation replies. On Zoho it also controls updates and deletions. Zoho Calendar and Contacts are available only for US and Australian accounts in this version.

Use `events/poll` on the combined or Calendar connector for `calendar.changed`. Supply an account, calendar ID and fixed window of at most seven days. Save the first cursor and repeat with the same arguments. A change notice means you should read the window again. Changes reversed between polls can be missed. Optional Google and Microsoft push hints are experimental. Zoho uses polling.

For new mail, use `check_new_mail` when your client cannot subscribe. Event clients can poll or use a signed HTTPS webhook. Keep cursors private, deduplicate deliveries by webhook ID and unsubscribe when finished. A provider watch can remain until expiry after local cancellation.

## Files and sharing

Start with `search_files` or `list_folder`, then use `get_file` to verify the name, owner and file ID. File changes and Share have separate switches. Confirm the account, target and recipient before sharing. WorkDrive file search, download and sharing can each need an extra grant. With several teams, supply a known folder ID. A direct-user list may omit inherited, group or link access.

## Contacts and tasks

Use `search_contacts` before creating a contact. Check for duplicates and distinguish a suggestion from a saved record. Zoho has no suggested-contact import. Its Edit Zoho contacts grant is separate. Edit only simple records, avoid concurrent changes and verify the result in the provider. Complex or repeated fields can prevent the edit.

Use `list_task_lists` before `list_tasks`. Check the chosen list before completing a task. Zoho personal tasks use dates without a time. Only projects found on scanned tasks are listed. Empty projects may be missing and personal list creation, renaming and deletion are unavailable.

## Docs, Sheets and Slides

Use Files to locate an item, then open it with the right area. For Word and PowerPoint, read the current revision before replacing text. Edits support limited plain text in small, modern Office files. Avoid concurrent editing. Zoho Writer and Show support creation but cannot replace text in an existing item. Writer needs broad WorkDrive permissions even for reading.

For Sheets, get the workbook, then read a small range such as `{"account":"work","workbook_id":"sample","sheet":"Summary","range":"A1:B4"}`. Replace the example ID and tab name. Excel range operations need work or school storage. Excel appends use a named table. Zoho Sheet can coerce CSV values. Appends start at column A after the last used row of the sheet and require an A1 range plus `zoho_append_sheet_end` set to true. Check that destination before approving. Replace cells is a separate switch.

For a cross-provider copy, read the source, preview the proposed destination and approve the change separately. Verify by reopening the destination and checking the original. A text copy can lose formatting. Copy values without running formulas and leave guests off event copies unless invitations are intended. A retry after a timeout may create a duplicate.

## Chat

List spaces and inspect the intended conversation before sending. Send chat messages is separate from mail Send. Teams requires a supported work or school account. Channels can need additional grants and thread replies apply to channels. Zoho Cliq excludes UAE accounts. Reply only when the thread can be linked to its parent conversation.

## Remove access or upgrade

Turn off a group or tool for an immediate restriction. Granting another service retains the account’s existing permissions. To reduce provider permissions, revoke the app in the provider, remove the account and link it again with the required services. For Microsoft, also remove the grant in the provider’s app permissions. Unsubscribe active notifications and remove unused client connections.

Before upgrading, record the working version, area selection, bindings and switches. Keep the prior package and a protected backup of the state and encryption key. Test the upgrade and rollback on an isolated copy. Confirm the account list, a permitted read, a refused change, restart and token renewal before switching over. Never use a production account in the local preview.
