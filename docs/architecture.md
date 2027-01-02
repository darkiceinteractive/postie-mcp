# How Postie fits together

A map for anyone reading or changing the code. For setting Postie up, see [setup.md](setup.md).

## The pieces

```mermaid
flowchart LR
  C["MCP client"] -- "OAuth, then /mcp" --> W["Worker<br/>src/index.ts"]
  B["Browser<br/>accounts page"] -- "/api/*, /login" --> W
  W --> H["Hub<br/>Durable Object<br/>src/hub.ts"]
  H -- "Google APIs" --> G["Google"]
  H -- "Microsoft Graph" --> M["Microsoft"]
  H -- "Zoho APIs" --> Z["Zoho"]
  H -- "webhooks" --> E["Event subscribers"]
```

Postie is one Cloudflare Worker, one Durable Object called the Hub, and one KV namespace (`OAUTH_KV`) that the OAuth library uses for MCP client sign-ins.

- **The Worker** (`src/index.ts`) receives every request. MCP traffic on `/mcp` goes through Cloudflare's OAuth provider library, which signs MCP clients in and hands the request to `src/mcp.ts`. Everything else (the accounts page, its API, Google, Microsoft and Zoho sign-in callbacks) goes to the default handler in the same file.
- **The Hub** (`src/hub.ts`) holds all of Postie's own state: linked accounts, their encrypted refresh tokens, the permission switches, setup values and event subscriptions, in the Durable Object's SQLite storage. Only the MCP client sign-in tokens live elsewhere, in `OAUTH_KV`. The Hub decides whether a tool may run and then runs it.
- **The accounts page** (`public/`) is plain HTML, CSS and JavaScript served as static assets. It talks to the Worker's `/api/*` routes and holds no secrets.

## A tool call, step by step

1. The client calls `tools/list`. The combined routes list the whole catalogue. Each area route lists that area's tools and `list_accounts`. The list stays the same as switches change.
2. The client calls a tool, for example `search` with `account: "work"`.
3. `src/mcp.ts` registers only the requested tool if it belongs to the connector, then passes the call to `Hub.callTool()`. An argument the tool does not list is refused before anything is read, as `src/areas.ts` makes every input strict.
4. The Hub resolves the account, reads the latest group and tool switches, and checks provider support and granted permissions before fetching data. Switch changes apply on the next call. The check runs again before each provider request, so removing an account or turning a switch off stops a call in progress. For `all`, the response identifies skipped accounts. If none qualify, the call returns an error.
5. The Hub runs the provider handler from the tool's area. `src/providers.ts` defines how to select the handler and check each provider's permissions.
6. The result goes back to the client with the account it came from.

`list_accounts` returns a summary only where both Read and the individual lookup switch are on. Hiding the default account from this list leaves the default unchanged. Each other tool uses its own switches and permissions, so turning off lookup alone does not disable other operations.

The gating in step 4 is the security boundary. It lives in the Hub only, never in the client or the page.

## Where to change things

| To change | Look in |
|---|---|
| Add or change a tool | One row in its area's tools file, listed in `src/areas.ts`. Mail rows and their Gmail handlers are in `src/mail-tools.ts`, with the Microsoft versions in `src/outlook-tools.ts` and the Zoho versions in `src/zoho-tools.ts`. Add a test in `test/` |
| What a switch allows | The tool row's `group` and scope; the check itself in `src/hub.ts`. A row's `withAttendees` and `intoShared` say when a call also needs Invites or Share |
| What differs between providers | `PROVIDERS` in `src/providers.ts` for the label, base scopes, scope matching, and which handler and scope of a tool row a provider uses. Calls that hold state (token issue, API clients, revoke, account check, photo, new mail) are a `switch` on the provider in `src/hub.ts` that ends in `unknownProvider()` |
| Add a service | Declare it in its area's `services`, or register a new area with its scopes, groups and tools in `src/areas.ts`. The link routes, accounts page and `AccountView.services` derive their entries from the registry. The Microsoft app registration and Google consent screen must list the new scopes |
| Add a provider | Add it to `Provider` in `src/mail-tools.ts`, then run `npx tsc --noEmit`: it reports `PROVIDERS` and every `switch` in `src/hub.ts` that needs a branch |
| Outgoing mail | Gmail messages are built by `src/mime.ts`, which emits only the allowed headers and rejects CR or LF in any header value. Outlook drafts are Graph JSON built in `src/outlook-tools.ts`, and Zoho drafts are JSON built in `src/zoho-tools.ts` |
| File tools | Rows and zod inputs in `src/files-tools.ts`; Google Drive calls in `src/google-drive.ts`, OneDrive calls in `src/onedrive.ts`, and WorkDrive calls in `src/zoho-workdrive.ts`. `src/areas/files.ts` declares the scopes and the `files`, `files_edit` and `share` groups |
| Contact tools | `src/contacts-tools.ts` holds the rows and the shared contact shape. Google calls the People API, Microsoft calls Graph contacts and `/me/people`. Zoho uses the Contacts service. `src/areas/contacts.ts` declares the scopes and the `contacts`, `contacts_edit` and `contacts_delete` groups |
| Task tools | `src/tasks-tools.ts` holds the rows and shared task shape. Google calls the Tasks API, Microsoft calls Graph To Do and Zoho uses personal Mail tasks. `src/areas/tasks.ts` declares the scopes and groups. Google and some Microsoft accounts drop a due time, and the result says so |
| Office formats | `src/office-*.ts` contains bounded ZIP and XML readers and blank Office templates. `src/zoho-writer.ts`, `src/zoho-sheets.ts` and `src/zoho-show.ts` use the corresponding regional services. |
| Gmail API calls | `src/gmail.ts`, with token refresh in `src/google.ts` |
| Microsoft Graph calls | `src/graph.ts`, with sign-in and token refresh in `src/microsoft.ts` |
| Zoho API calls | `src/zoho-client.ts` (the token cache, one refresh on a rejected token, one wait when throttled), with sign-in, data centre table and token calls in `src/zoho.ts`. The data centre comes from a fixed table, never from a URL in a request |
| The log line of each tool call, and the error class used in every other log | `src/call-log.ts`; see [Read the logs](handbook.md#read-the-logs) |
| Linking a mailbox | `src/google-link.ts`, `src/microsoft-link.ts` and `src/zoho-link.ts` |
| Owner sign-in and the MCP sign-in screen | `src/authorize.ts`, with cookies and security headers in `src/session.ts` |
| First-run setup page | `src/setup.ts`, saved through `/api/setup` in `src/api.ts` and `saveSetup` in `src/hub.ts` |
| Token encryption | `src/crypto.ts` |
| New mail events | `src/events.ts`, the `events/*` routing in `src/mcp.ts` and the event methods in `src/hub.ts`; see [events.md](events.md). `src/grants.ts` finds the clients that are still signed in, so that a webhook ends with its client's access |
| The accounts page | `public/app.js`, styles in `ui/app.css` (built to `public/style.css` with `npm run build:css`) |
| The installer | `cli/` (`npx postie-mcp`); every subcommand except the interactive `setup` prints one JSON object |
| The install link used by agents | `install-link/`, a separate small Worker that serves the [setup instructions](../AI-AUTO-SETUP.md) |
| Postie skills | `plugins/postie-skills/skills/`, with ZIP files rebuilt by `npm run build:skills` |

## Secrets and where they live

- `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET`, `OWNER_EMAILS` and `TOKEN_KEY` are Worker secrets, or are entered once on the first-run setup page and kept in the Hub, encrypted.
- Refresh tokens for each mailbox are encrypted with `TOKEN_KEY` before they are stored.
- Nothing secret is sent to the accounts page, written to logs, or kept in the repository. Postie's own log lines hold no addresses, arguments or provider messages either: use `errorClass` in `src/call-log.ts`, never an error's message. The sign-in library reports refusals through `onError` in `src/index.ts`, which logs only the code. `.dev.vars.example` holds names and placeholders only.

## Tests

Everything runs without a network or a real mailbox.

- `test/`: server tests with Vitest against a fake Google (`test/fake-google.ts`) and a fake Microsoft Graph (`test/fake-microsoft.ts`) and a fake Zoho (`test/fake-zoho.ts`).
- `test/ui/`: the accounts page in headless Chrome against `test/ui/stub-server.mjs`, which you can also run on its own to see the page.
- `cli/test/`: installer tests with Node's own test runner.
- `install-link/test/`: tests for the install-link Worker.

`npm run check` runs `wrangler types`, the type check and every suite above. The live runner, the connect and permission matrix and the upgrade rehearsal have their own commands, see [live tests](live-tests.md).

## Areas

Each area defines its provider scopes, switch groups, tools and optional services in its own module. Register it in `src/areas.ts`; the tool, group and service catalogues and account page state are derived from that ordered list. An empty provider scope list marks an area unavailable for that provider. Tool access remains subject to account status, switches and granted scopes in the hub.
