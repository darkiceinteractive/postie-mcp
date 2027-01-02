# Security

Postie can access linked Google, Microsoft and Zoho accounts. Please report suspected security issues privately.

## Reporting a problem

On GitHub, open **Security** in this repository and choose **Report a vulnerability**. Explain what you found, how to reproduce it and what might be affected. Leave credentials, personal information and account content out of the report.

You'll get a reply within a few days. Fixes ship as a new release, and the [setup guide](docs/setup.md#updating-later) covers updating a deployment.

## How it is put together

- Each person runs their own copy with their own Google OAuth client, and their own Microsoft Entra app or Zoho client if they add those accounts. There is no shared service and there are no shared credentials.
- An installation has one set of linked accounts. Only the owner addresses (`OWNER_EMAILS`) can sign in to the accounts page or authorise a client, and every owner can manage all of those accounts. Postie checks the owner list again on every MCP request.
- MCP clients sign in with OAuth 2.1 and PKCE. The consent page names the client and where access will be sent. Consent covers all connector addresses on the installation, including any access enabled later. An area address narrows the tools on that route. The same token works on the combined route. Use `POSTIE_AREAS` to restrict the whole installation.
- The server checks the installed areas, provider grants and each account's group and tool switches on every call, and again before each request to a provider. Removing an account, turning a switch off or ending an MCP client's access therefore also stops a call in progress before its next request. If a change had already begun, the message says so.
- A tool that relies on a permission shared with another area requires the full area grant shown on the accounts page, including for searches across accounts or areas. A partial grant from another area is insufficient. Some grants cover multiple areas in full, such as Microsoft's `Files.ReadWrite`. Check the switches after linking. File changes and some other edits default to on. Mail sending, chat sending, file sharing, calendar changes, invitations and text or cell replacement default to off. Mail must go through a draft before sending. A change to an event that someone else organises, or whose guest list is hidden, counts as an invitation.
- Moving, uploading or creating a folder inside a folder that is shared with other people, or owned by someone else, counts as file sharing and needs the Share switch. On Zoho WorkDrive that covers every folder outside the account's own My Folders. Inside My Folders, Postie checks the folder's own shares, publishing and external links, so access that comes from a parent folder may not be seen. The Share switch does not stop edits to a document, sheet or presentation that is already shared. Those follow their own switches.
- Label changes and filters cannot move mail to Trash or Spam, so switching off `trash` cannot be bypassed with `modify_labels` or `create_filter`.
- If several accounts share an email address, use a unique alias to select one. The explicit `default` selector follows the account marked as default.
- Postie encrypts stored provider refresh tokens with AES-GCM using `TOKEN_KEY`, a random IV per record and the account ID as additional data. Stored Zoho access tokens, provider app secrets saved through the accounts page and webhook signing secrets are also encrypted.
- If `TOKEN_KEY` changes, saved sign-ins cannot be read. The accounts show the status `unreadable` and webhooks pause. Restore the previous key and everything works again. Under a new key, add each account again, enter the Microsoft and Zoho app details saved on the accounts page again, and have each app subscribe to its webhooks again.
- Removing an account deletes its saved sign-in here first and then asks Google or Zoho to revoke it. If the page says the revoke was not confirmed, remove the app in that provider's account settings. Microsoft has no such request, so always remove the app in the Microsoft account as well.
- A tool refuses an argument it does not list, before anything is read or changed.
- The account page sets a strict Content Security Policy, checks the Origin of every change, and uses a signed `__Host-` session cookie.
- Postie passes message bodies, attachments and file contents to the client that asked for them and does not store them. With [event subscriptions](docs/events.md), it stores callback addresses, subscription filters and cursors. Queued mail notifications can contain account and message identifiers, sender, recipients, subject and date. They exclude message bodies. Calendar change notices use a snapshot hash and omit event text. Unsubscribing stops further dispatches. A request already sent may still arrive.
- Each webhook is tied to the MCP client that set it up. When that client's access ends, Postie sends each webhook one last signed notice, with no mail in it, and deletes it. That normally happens within a minute, or within about half an hour if the sign-in store is slow to show the change. If the sign-in expired by itself, it can take about a day. The accounts page lists every webhook and can remove it. It shows the receiver's host, never the signing secret or the full address. A webhook set up before version 0.3.0 is not tied to a client until that client renews it, so check the list after upgrading and remove any you do not recognise.
- With browser setup, `SETUP_CODE` is the one Worker secret. Treat it as the master secret for that copy. Postie derives an encryption key from it, and uses AES-GCM to store the owner address, Google app credentials and generated token key. Failed attempts are limited to 10 per address and 100 overall per hour. Changing a working setup after the owner signs in also requires an owner session, and the owner list must keep the signed-in address. To hand the server to someone else, list both addresses first, or set `OWNER_EMAILS`. Losing the encryption key can require relinking accounts, restoring app credentials and subscribing again. The command-line installer uses separate Worker secrets.

## Out of scope

Issues that require prior control of the installation or the owner's sign-in account.
