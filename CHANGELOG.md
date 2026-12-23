# Changelog

All notable changes to Postie are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [0.3.0] - Unreleased

The automated checks use synthetic providers. Live provider acceptance is separate.

### Added

- A connect, disconnect and permission matrix, `npm run test:matrix`, that now gates every build.
- Nine areas: Mail, Calendar, Files, Contacts, Tasks, Docs, Sheets, Slides and Chat. What each provider supports differs, see [provider coverage](docs/provider-coverage.md).
- Zoho accounts, including Zoho Mail, alongside Google and Microsoft.
- A connector address for each area, such as `/mcp/calendar`, and `/mcp/smart` for account lookup, saved access status and person search.
- The `postie_status` and `find_person` tools.
- Area selection at install time.
- A step-by-step wizard for adding accounts, a row of area icons on each account and a way to request several permissions at once.
- Polling and signed webhooks for changes in a fixed window on one calendar.
- Skills for copying document text and sheet values between providers and for one-way calendar copies.

### Changed

- `tools/list` no longer hides tools that are switched off. The list stays stable and the call is refused instead.
- An MCP request over 4 MiB is refused with HTTP 413.
- Long reads can report progress before the final result.
- Every pull request now passes one required check that covers types, tests with coverage floors, the installer on Linux, macOS and Windows, the interface, the package, a self-hosted start, a performance budget and workflow lint. A release is staged only from a commit whose CI passed. An optional nightly run checks a separate test server.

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

### Security

- Tighter checks on account identity and event subscriptions.
- Tighter checks on the headers of outgoing Gmail drafts. Control and line separator characters are refused, header values have a length limit, addresses are parsed in linear time and long lines are folded. A display name that only looks like an encoded word is quoted, so it cannot hide a second recipient.

### Upgrading from 0.2

- With the installer, include every area you want to keep. Areas you leave out are switched off. The wizard offers Mail only unless you say otherwise.
- A server with no `POSTIE_AREAS` setting, such as one deployed from the GitHub copy, offers all areas. Each area still needs its provider permission and account switches.
- If you tried the preview on a separate Worker, pass `--name` with that Worker's name to keep updating it.

## [0.2.2] - 2026-12-18

### Fixed

- When a Google and a Microsoft account share an email address, the address alone now asks for an alias. `list_accounts` returns only accounts that allow lookup. See the [maintenance notes](docs/maintenance-0.2.2.md).
- Outlook search reports when more results are available, colliding message IDs no longer repeat in a multi-account mail poll, and discovery and Gmail search responses are smaller.

### Changed

- Stable npm releases need manual approval by the owner.

## [0.2.1] - 2026-12-12

### Changed

- Licence changed to AGPL-3.0-only. Releases up to and including 0.1.1 stay under MIT.
- npm releases are published from GitHub releases with trusted publishing.

## [0.2.0] - 2026-12-12

### Added

- `check_new_mail` for clients that cannot receive events, MCP Events for new and sent mail, and mail skills.
- `connect` lists every supported client on the machine with its command or steps.
