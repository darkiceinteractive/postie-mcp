# Keeping tool lists and results small

The existing connector and `/mcp/all` list the whole catalogue. An area connector such as `/mcp/calendar` lists that area's tools and `list_accounts`. The connector paths share sign-in and account permissions.

The local demo returned 14,418 bytes of compact JSON for the 23 mail tool definitions, down from 16,184 bytes. The 82 definitions across all areas took 65,354 bytes. These figures exclude the response envelope. Estimates on the accounts page use four bytes per token. The actual count depends on the client.

Mail search accepts `detail: "compact"` to omit labels and shorten snippets. The default remains `"full"` for compatibility. Gmail search groups up to five thread summaries per HTTP request. Ten threads take one search and two batches. Gmail still counts each operation within the batch. Custom provider addresses retain individual requests. If a batch is too large, a single-account search can retry the reads individually when the request budget permits.

## Discovery and calls

Discovery reads the catalogue without fetching accounts or provider data. A client can keep that list for the session. A named call registers only the requested tool if it belongs to the connector. The Hub checks switches and permissions on each call. The accounts page uses a separate snapshot of which tools are currently usable. The Worker bundle contains all areas. The client chooses when to load definitions and which calls to send.

A request for `account: "all"` on a supported read runs that one operation across eligible accounts. The response names accounts skipped because of permissions or request limits. A call can make several provider requests, for example to look up folders, page through results or read a document through file storage.

At the default budget of 36 provider requests, a search across ten Gmail accounts can fetch five thread summaries per account, including room to refresh each token. For a folder listing, Drive and OneDrive each need one page request. WorkDrive needs four requests to identify the team, member and private space and read its first page. A ten-account WorkDrive root listing can therefore cover seven cold accounts. Postie names the others so you can request them individually.

## Transport

Postie uses stateless Streamable HTTP. A client can receive JSON or a server-sent event stream. The current tools return one complete result per call. They do not progressively deliver rows, messages or file contents. Polling and webhooks for mail changes are separate.

Tool discovery negotiates gzip on both response formats. The response varies by `Accept-Encoding` and is private and non-cacheable. Ordinary event streams remain uncompressed to avoid delaying progress. The runtime or reverse proxy handles other JSON responses and static assets. On a self-hosted deployment, enable compression for JSON and text assets, preserve existing content encodings and keep buffering off for event streams.

Provider reads request gzip when possible. The provider decides whether to compress. Range reads and explicit encoding choices are respected. A provider request has a 30 second deadline including response reads, with a 16 MiB decoded response limit. Multi-account reads and event scans share a 16 MiB provider data allowance across their clients per operation. Some tools have smaller limits. Check the outcome of a timed-out write before retrying.

The MCP POST body limit is 4 MiB. Ordinary account settings accept at most 64 KiB and setup accepts 8 KiB. Existing mail webhook queues from before account binding cannot safely replay unverified payloads. An authorized receiver can use the gap event's cursor to poll for missed mail within the replay window.
