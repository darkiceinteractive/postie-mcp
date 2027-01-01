# Changelog

All notable changes to Postie are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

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

[0.2.3]: https://github.com/darkiceinteractive/postie-mcp/releases/tag/v0.2.3
[0.2.2]: https://github.com/darkiceinteractive/postie-mcp/releases/tag/v0.2.2
[0.2.1]: https://github.com/darkiceinteractive/postie-mcp/releases/tag/v0.2.1
