# Changelog

All notable changes to Postie are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [0.3.0] - Unreleased

The automated checks use synthetic providers. Live provider acceptance is separate.

### Added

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

### Security

- Tighter checks on account identity and event subscriptions.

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
