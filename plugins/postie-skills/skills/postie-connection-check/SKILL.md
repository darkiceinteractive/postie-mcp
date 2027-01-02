---
name: postie-connection-check
description: Check which Postie accounts and areas are available when a requested search or workflow may be missing an installation, account link or permission.
---

# Check Postie connections

On `/mcp`, `/mcp/all` or `/mcp/smart`, call `postie_status` with the relevant `area` or `account` when known. Summarise available accounts and the requested area's status, including missing installation, account links, permissions or switches. Do not treat an unavailable or unchecked area as empty.

If `postie_status` is unavailable, call `list_accounts` where available and report what it establishes and what remains unknown. Area-only connectors may not expose status across areas; offer to connect the combined or smart endpoint. If no Postie tools are available, say that Postie needs to be connected. Give the user the specific missing step, but do not perform setup, link accounts or grant permissions on their behalf.
