# Changelog

All notable changes to Postie are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [Unreleased]

### Added

- `reply_draft` gives a `recipient_warning` when a Reply-To address sends the reply to someone other than the sender, leaves out one of several senders, or comes with a sender that cannot be read. It says so more plainly when the domain differs (#182).
- The accounts page and `postie_status` show the version the server runs, and `doctor` prints the version of the installer. Nothing shows it before sign-in (#187).
- Every tool call writes one log line with the tool, provider, outcome, duration, number of provider requests and error class. These lines hold no addresses, arguments or provider error text. Workers Logs is now on. See [reading the logs](docs/handbook.md#read-the-logs) (#186).
- The Microsoft app form takes the secret's expiry date, if you give one. The accounts page and `postie_status` warn from 30 days before it. When Microsoft refuses the secret, the error says so and where to replace it (#178).
- `find_free_time` takes `account: "all"` or a list of accounts and gives the time free in all of them. It names any account it could not check and marks the answer as not complete (#184).

### Fixed

- Installer: the guided setup, `deploy --yes` and `secrets` stop before any change on an existing Worker that has no `TOKEN_KEY` secret, and say how to keep it. A new Worker now gets its `TOKEN_KEY` as soon as it is deployed (#196).

## [0.3.0] - 2027-01-02

Postie now covers nine areas on Google, Microsoft and Zoho. If you run 0.2.2 or 0.2.3, read [upgrading from 0.2](#upgrading-from-02) before you update.

### Added

- Nine areas: Mail, Calendar, Files, Contacts, Tasks, Docs, Sheets, Slides and Chat. What each provider supports differs, see [provider coverage](docs/provider-coverage.md).
- Zoho accounts, including Zoho Mail, alongside Google and Microsoft.
- A connector address for each area, such as `/mcp/calendar`, and `/mcp/smart` for account lookup, saved access status and person search.
- The `postie_status` and `find_person` tools.
- Area selection at install time.
- A step-by-step wizard for adding accounts, a row of area icons on each account and a way to request several permissions at once.
- Polling and signed webhooks for changes in a fixed window on one calendar.
- The accounts page lists every webhook, with its account, the host it sends to, its expiry, state and last error, and a Remove button.
- Files in Google shared drives can be searched, listed, opened, exported and changed. An incomplete search says so.
- Search results mark a conversation that holds an unsent draft with `has_draft`.
- 21 more skills, 27 in all, for calendars, people, files, documents, tasks and setup checks, including skills for copying document text and sheet values between providers and for one-way calendar copies.
- Guides for [AI clients](docs/clients.md), [commands and settings](docs/cli.md) and [troubleshooting](docs/troubleshooting.md), a [handbook](docs/handbook.md) for the nine areas and a [tool reference](docs/tools.md) made from the code.
- Steps for receiving new mail [events](docs/events.md#claude-code) in Claude Code.
- A connect, disconnect and permission matrix, `npm run test:matrix`, that gates every build, and a rehearsal of the upgrade from 0.2.2 and back, `npm run test:upgrade`.

### Changed

- Postie has a new logo, a mailbox in the shape of a P with its flag up, in the app, the site and the README.
- A new README, updated setup guide and new screenshots.
- Outlook restores drafts to Drafts and all other mail to the Inbox. If Outlook omits draft status, the thread stays in Deleted Items.
- Standalone installations now honour all documented environment settings, including Microsoft credentials and the request budget.
- Calendar changes start off for new accounts. Saved choices are kept.
- File reads, workbook reads and exports need their own area grant when the provider permission is shared. Check the account switches after linking. A single Microsoft grant can fully cover several areas.
- `tools/list` no longer hides tools that are switched off. The list stays stable and the call is refused instead.
- Every tool refuses an argument it does not list, and names it. It used to ignore the argument and report success.
- Replies: `reply_draft` picks the recipients the same way on Gmail, Outlook and Zoho. If the latest message is your own, the reply goes to the people you wrote to. Mail that a website form sent from your own address is answered at the visitor's Reply-To address. When that cannot be told from mail you sent, the result names whoever is not on the reply. Your account's own address is left out unless the thread is a note to yourself. With `reply_all`, another address of yours can be in Cc. Messages in Spam or Trash are passed over and the result says so. A Reply-To that names only you is ignored. A message that names nobody to reply to is refused, and so is a thread where your messages went only to Bcc addresses.
- Drafts: `update_draft` refuses a Gmail draft with attached or inline files instead of removing them. On Zoho, `update_draft` and `send_draft` refuse a draft with an image inside the text. On Gmail and Zoho, a draft with a recipient that cannot be read is refused instead of losing that person, unless you give a new list in its place.
- Labels: `modify_labels` and `create_filter` can no longer set Spam, Trash, Sent or Draft.
- Filters: on a Microsoft account, `create_filter` refuses `INBOX`, `UNREAD` and `STARRED` as the label, instead of saving an inbox rule that did nothing.
- Search: Outlook and Zoho refuse Gmail operators they cannot apply, such as `larger:` and `filename:`, instead of returning nothing. `newer:` and `older:` now work there. A label that does not exist is refused by name.
- Search: a query over 2,000 characters is refused on every provider.
- Search: Outlook also takes its own `body:`, `attachment:`, `participants:`, `recipients:`, `importance:` and `kind:`.
- Calendar: changing or deleting an event that someone else organises, or whose guest list is hidden, needs the Invites switch.
- Calendar: changing, deleting or answering a repeating Zoho event is refused, because Zoho applies the change to every occurrence. Changing the description of an Outlook online meeting is refused, because it removed the join link.
- Files: uploading, creating or moving something into a folder that other people can see, or that someone else owns, needs the Share switch. A folder in the trash is refused.
- Files: reading a file as text is refused when it is not UTF-8. `replace_document_text` refuses text that also appears in a date, person or link chip.
- Installer: the guided setup and `secrets` stop on a server that was set up in the browser, because a new token key would cut off every linked account. The guided setup and `deploy --yes` also stop when they cannot check for an existing server.
- Saving the setup page again is refused if the owner list leaves out the owner who is signed in.
- An MCP request over 4 MiB is refused with HTTP 413.
- Long reads can report progress before the final result.
- Every pull request now passes one required check that covers types, tests with coverage floors, the installer on Linux, macOS and Windows, the interface, the package, a self-hosted start, a performance budget and workflow lint. A release is published only from a commit whose CI passed. An optional nightly run checks a separate test server.

### Fixed

- Zoho: empty calendar ranges, contact searches, contact groups and task lists no longer fail; contacts can be updated; `list_tasks` returns completed tasks; a missing contact is reported as not found.
- Zoho: listing chat spaces failed, and channels were never listed. Found by a live run.
- Microsoft: task lists and tasks work on personal accounts; a deleted task or contact is reported as not found.
- Google: a deleted task is reported as deleted instead of open.
- Microsoft: adding a slide or appending text to an existing PowerPoint or Word file failed with a conflict, because the save refused to replace the file it had just read. Found by the first live run.
- Zoho: `get_presentation` failed, `read_slides` returned no text and `append_rows` reported the range you gave instead of the rows it filled. Found by a live run.
- `update_draft` on a Gmail draft keeps a send-as From address and the display names on To, Cc and Bcc (#49).
- `get_attachment` on Gmail checks the size before it downloads anything (#17).
- Outlook search with a query returns the newest conversations first, and no longer drops the newest one when it searches several folders (#50).
- A rate limit answer from Gmail or Microsoft no longer causes a second token refresh, and Gmail requests are repeated once after one (#48).
- `events/poll`, webhooks and `check_new_mail` work through any number of mailboxes in turn. They used to stop at 12 or more (#44).
- A revoked or expired sign-in asks for a new sign-in, and a missing permission asks for that permission only, while the other areas keep working (#74).
- `reply_draft` on Gmail works in very long threads and in threads with a malformed message id.
- Replies: a follow-up to mail sent from a send-as alias goes to the recipient, not back to you. Reply all leaves out your plus addresses, lists each person once and works on mail to a group or to undisclosed recipients. An Outlook reply draft whose recipients cannot be set is deleted, or the error says it is still in Drafts.
- Replies: everyone in an address list with semicolons, loose quotes or loose brackets is kept, and anyone who has to be left out is named in the note. An old address in a comment behind a name is not taken for a person. On Zoho Mail the reply goes to the Reply-To address when the sender set one.
- Sending: a second `send_draft` call while the first is running no longer sends the mail twice, and a Zoho draft that was sent but could not be deleted cannot be sent again. When the answer to a send is lost, the result says the mail may have been sent and to check Sent.
- Forwarding: Outlook and Zoho list the attachments carried onto the draft, and Gmail says when the quoted text is incomplete.
- Gmail: a message with a plain footer, or with text split around a file, is read in full. The text of an attached email is no longer shown as the sender's own. A line in square brackets says when an attached email is not shown or a part was too large to return, so such a message no longer reads as empty.
- HTML mail reads correctly on Gmail and Zoho, with table cells kept apart and symbols such as pound and euro signs decoded. Very large HTML messages and address lists built to be slow no longer stall.
- Zoho Mail: quoted text is kept when reading, forwarding and sending, and plain text with an address in angle brackets is no longer treated as HTML.
- Search: an unsent draft is no longer shown as the latest message, and a Gmail thread deleted during a search no longer fails the whole search.
- Search: Outlook looks past the newest 50 messages for starred, labelled and unread mail and for dates, and says when older mail was not checked. Zoho reads dates in the mailbox's own time zone, so mail near the edge of a range is no longer missed. Zoho looks beyond the Inbox for unread, starred and all mail, and includes Spam and Trash when asked. A Zoho label search includes archived and sent mail.
- Search: Outlook and Zoho answer a condition given twice, `OR` beside a filter, a space after a colon or an empty condition as Gmail would, or refuse it with what to write instead. They used to answer a different question. An excluded group such as `-(tax bill)`, which Outlook answers with nothing, is written out word by word.
- Search: on Outlook, two conditions on the same field, such as `subject:tax subject:bill`, must both match, where either one was enough. On Outlook and Zoho, `label:INBOX`, `label:UNREAD` and the other built-in labels work, a label is found as Gmail finds it (`label:tax-2026` for "Tax 2026"), `AND` can be written out, and `from:(me OR alice)` means you. Titles such as `Review - Q3 (draft)` and `Weekly: planning` can be searched as plain words.
- Adding the Inbox label to mail in Trash or Junk on Outlook and Zoho no longer reports success when nothing moved.
- Calendar: a Zoho event with no length no longer stops a list, and an event with times that cannot be read is left out with a note instead of failing the whole list.
- Calendar: Google lists no longer miss events after a short or empty page, and all-day events come before the timed events of the same day.
- Calendar: adding a guest keeps the other guests' answers on Google, and keeps optional guests and rooms on Outlook. Moving an Outlook or Zoho event without naming a time zone keeps the event's own zone.
- Outlook Calendar: times in the hour repeated when daylight saving ends are kept, and a change that was made is no longer reported as failed when only reading it back failed.
- Google Docs: a document with images, chips or page breaks can be read, with placeholders. Tab ids such as `t.0` are accepted, a read lists the other tabs, and appended text starts a new paragraph.
- Slides, Word and PowerPoint: tables and word art in Google Slides are read, PowerPoint line breaks and Word non-breaking hyphens are kept, and Word text boxes and moved text are read once.
- Files: `get_file` says when Google withholds a file's sharing list, and a Google spreadsheet read as text says it holds the first sheet only.
- Contacts: Outlook search and `find_person` also read other contact folders and say when one could not be read. Names match however their accents and apostrophes are typed, and names in scripts such as Hindi and Thai are accepted. One contact with several addresses counts as one person.
- Contacts: updating emails or addresses keeps the labels of the entries that did not change, and a second Outlook postal address no longer moves the first. A contact that was already deleted is not changed.
- Tasks: Microsoft To Do dates, times and reminders are right in every Windows time zone, and one that cannot be converted is left blank with a note. When Microsoft keeps only the date of a due time, the result says so. A Google task that was already deleted is not changed.
- Teams: `list_chat_spaces` no longer fails when more than 50 results are asked for.
- Accounts: a revoked sign-in is noticed everywhere, and an account that recovers works again on the next call. Google and Microsoft sign-in errors name the cause.
- Accounts: after `TOKEN_KEY` changes, accounts show "Cannot be read" and say what to do. Restoring the old key brings them back. A key of the wrong length shows a page that explains it.
- Accounts: removing, linking or choosing a default account is no longer undone by a late answer from the provider.
- Webhooks: a subscription no longer ends at once on a server that was set up in the browser.
- Webhooks: on a server that was set up in the browser, subscriptions are now kept while `SETUP_CODE` is wrong, and carry on once it is put right.
- Webhooks: one that waits for a switch, a sign-in or the Mail area says so and carries on by itself, and mail already queued is held and delivered later instead of being dropped. A calendar webhook ends with a notice when its account is removed or replaced.
- Webhooks: a mailbox with no new mail for a week is no longer reported as having skipped mail, and a message moved back to the inbox is not normally reported as new again. Renaming an account no longer drops an event that is waiting for a retry.
- Webhooks: messages stay small on busy Outlook accounts, so receivers with a 100 KB limit accept them. An app can subscribe again after `TOKEN_KEY` changes.
- Installer: updates keep the variables set in the Cloudflare dashboard, such as `PUBLIC_URL`.
- Self-hosting: a server behind an HTTPS proxy accepts the sign-ins it issues, and the Docker image builds on arm64.
- Installer: on Windows, a list of areas is passed on correctly when wrangler runs through npx.

### Security

- A webhook ends, with a signed `terminated` notice, when the app that set it up no longer has access. Before, it kept receiving the sender, recipients and subject of new mail.
- Removing an account, turning a switch off or ending an app's access stops calls that are in progress before their next request to the provider. If a change had already begun, the message says so.
- Attendee text that could be read as two different addresses is refused, so a crafted entry cannot invite someone while Invites is off.
- Private host names written with a trailing dot are refused as webhook addresses.
- Tighter checks on account identity and event subscriptions.
- Tighter checks on the headers of outgoing Gmail drafts. Control and line separator characters are refused, header values have a length limit, addresses are parsed in linear time and long lines are folded. An address with two dots in a row, or a dot just before the @, is refused. A display name that only looks like an encoded word is quoted, so it cannot hide a second recipient.

### Upgrading from 0.2

- If you run 0.2.3, you already have the changes below to Gmail drafts with files, Gmail labels and filters, and Outlook replies after your own message.
- Linked accounts, switches and connectors on `/mcp` carry on. Update the same way you installed, with the same `--name` if you gave one. See [updating](docs/cli.md#updating).
- With the installer, include every area you want to keep. Areas you leave out are switched off. The wizard offers Mail only unless you say otherwise.
- A server with no `POSTIE_AREAS` setting, such as one deployed from the GitHub copy, offers all areas. Each area still needs its provider permission and account switches, so an account linked on 0.2 keeps working for mail and gets nothing more until you choose Allow.
- `/mcp` now lists every tool of the installed areas, switched on or not. To keep the list short, connect to an area address such as `/mcp/mail` instead.
- If you set the server up with the deploy button, update it by bringing this release into your copy of the project on GitHub. `npx postie-mcp` stops on that server without changing it.
- If you tried the preview on a separate Worker, pass `--name` with that Worker's name to keep updating it.
- A saved prompt or script that passes an argument a tool does not list now gets an error that names the argument. Remove it.
- On Outlook, a reply after your own latest message goes to the people you wrote to, not to the last other person in the thread. Check the recipients in the draft.
- A Gmail draft with files can no longer be changed with `update_draft`. Edit it in Gmail, or write a new draft.
- `modify_labels` and `create_filter` refuse Spam, Trash, Sent and Draft. Use `trash` and `untrash`, and mark spam in the mail app.
- Outlook searches that use Gmail operators such as `larger:` or `filename:` are refused. Leave the operator out.
- A webhook on one account carries on, unless its name now means another account. In that case it ends and the app must subscribe again. Mail that was waiting for delivery during the upgrade arrives as a `gap` notice.
- A webhook set up on 0.2 is tied to its app only once the app renews it. Check the list on the accounts page and remove any you do not know.
- Before you go back to 0.2.2 or 0.2.3, remove your Zoho accounts. Both take them for Google accounts and would send their tokens to Google. See [how to roll back](docs/release.md#rollback).

## [0.2.3] - 2027-01-01

### Fixed

- Outlook restores drafts to Drafts and all other mail to the Inbox. If Outlook omits draft status, the thread stays in Deleted Items.
- Standalone installations now honour all documented environment settings, including Microsoft credentials and the request budget.
- `update_draft` refuses a Gmail draft with an attached or inline file instead of dropping the file.
- `reply_draft` passes over messages in Spam, Junk, Trash and Deleted Items, and says so.
- `reply_draft` picks recipients by the same rules for Gmail and Outlook. After your own last message it answers the people you sent it to, and it never adds the account's address unless the thread is only a note to yourself. Mail that a website form sent from your own address is answered at the visitor's Reply-To address. When that cannot be told from mail you sent, the result names whoever is not on the reply. With `reply_all`, another address of yours can be in Cc.
- `reply_draft` ignores a Reply-To that names only you. It refuses a message with no sender address, and a thread where your messages went only to Bcc addresses.
- Gmail `reply_draft` and `update_draft` no longer take an address from inside a quoted name or a comment. Gmail drafts refuse an address with two dots in a row or a dot just before the @. When an address cannot be read, `reply_draft` names who it left out and `update_draft` refuses the draft.
- An Outlook reply draft whose recipients cannot be set is deleted, or the error says it is still in Drafts.
- Gmail `modify_labels` and `create_filter` no longer set or remove Spam, Trash, Sent or Draft.
- The text of a Gmail message keeps a footer part and text either side of a file, and leaves out attached emails.
- A line in square brackets in the text of a Gmail message says when a part was too large to return or an attached email is not shown. A message that is only an attached email says so.
- Gmail `forward_draft` says when the quoted text is incomplete.
- A Gmail message with badly broken HTML, or a very long broken address, no longer takes many seconds.
- A send that gets no clear answer says the mail may have gone and to check Sent.
- `forward_draft` says which drafts carry the original's attachments.
- The installer no longer puts a new encryption key on a server set up in the browser.
- The guided setup stops before it deploys when it cannot check for an existing server.
- A redeploy keeps variables set in the Cloudflare dashboard.
- Webhook subscriptions no longer end at once on a server set up in the browser.

### Added

- Guides for [AI clients](docs/clients.md), [tools](docs/tools.md), [commands and settings](docs/cli.md) and [troubleshooting](docs/troubleshooting.md).
- Steps for receiving new mail [events](docs/events.md) in Claude Code.

### Changed

- A new README, updated setup guide and new screenshots.
- Package description and keywords.
- `ws` is pinned to 8.23.4 for development and tests, as 8.23.1 has known faults.

## [0.2.2] - 2026-12-18

### Fixed

- When a Google and a Microsoft account share an email address, the address alone now asks for the short name. The default account still works.
- `list_accounts` returns only the accounts that allow lookup.
- Outlook search reports when more results are available, including in Junk and Deleted Items.
- Checking for new mail keeps mailboxes separate when their message ids overlap.

### Changed

- Tool discovery is about 80% smaller for clients that accept gzip.
- Gmail search asks Google for fewer fields.

## [0.2.1] - 2026-12-12

### Changed

- Licence changed to AGPL-3.0-only. Releases up to and including 0.1.1 stay under MIT.
- npm releases are published from GitHub with provenance.

## [0.2.0] - 2026-12-12

### Added

- `check_new_mail` for clients that don't receive events, and MCP events for new and sent mail.
- Six mail skills.
- `connect` lists every supported AI client on the machine with its command or steps.

[0.3.0]: https://github.com/darkiceinteractive/postie-mcp/compare/v0.2.3...v0.3.0
[0.2.3]: https://github.com/darkiceinteractive/postie-mcp/releases/tag/v0.2.3
[0.2.2]: https://github.com/darkiceinteractive/postie-mcp/releases/tag/v0.2.2
[0.2.1]: https://github.com/darkiceinteractive/postie-mcp/releases/tag/v0.2.1
