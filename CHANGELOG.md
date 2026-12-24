# Changelog

All notable changes to Postie are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [0.2.3] - Unreleased

### Added

- Guides for [AI clients](docs/clients.md), [tools](docs/tools.md), [commands and settings](docs/cli.md) and [troubleshooting](docs/troubleshooting.md).
- Steps for receiving new mail [events](docs/events.md) in Claude Code.

### Changed

- A new README, updated setup guide and new screenshots.
- Package description and keywords.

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

[0.2.3]: https://github.com/darkiceinteractive/postie-mcp/compare/v0.2.2...main
[0.2.2]: https://github.com/darkiceinteractive/postie-mcp/releases/tag/v0.2.2
[0.2.1]: https://github.com/darkiceinteractive/postie-mcp/releases/tag/v0.2.1
