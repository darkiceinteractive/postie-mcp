# Connect your AI client

Your connector address is your server address with `/mcp` on the end, for example `https://postie.example.workers.dev/mcp`. The accounts page shows yours with a Copy button. Below it is written `<address>`.

Each client signs in once, in the browser. Pick your **owner address**, the Google address you sign in to the server with. Accounts you add later appear in the same connector.

## Choose an address

`/mcp` offers every area installed on your server. If you mostly use one area, connect to just that one and your client has fewer tools to choose from.

| Address | What the client sees |
|---|---|
| `/mcp` or `/mcp/all` | Every installed tool, account status and person search |
| `/mcp/smart` | Only `list_accounts`, `postie_status` and `find_person` |
| `/mcp/mail`, `/mcp/calendar`, `/mcp/files`, `/mcp/contacts`, `/mcp/tasks`, `/mcp/docs`, `/mcp/sheets`, `/mcp/slides`, `/mcp/chat` | One area, plus `list_accounts` |

You can add more than one, each under its own name. One sign-in works for all of them, so an address is a way to keep the tool list short and not a limit on access. Use the installed areas, permissions and switches for that.

An area that isn't installed answers with a 404. Notifications need `/mcp`, `/mcp/all` or the address of the area they come from.

## Let the installer work it out

```bash
npx postie-mcp connect --url https://postie.example.workers.dev
```

This lists each AI tool it finds on your computer, command line tools and, on a Mac, apps in the Applications folder, with the command or the steps for each. It only prints them. Nothing is run or changed until you do it.

The steps use the `/mcp` address. To connect an area address instead, use the same steps with that address and a name such as `postie-calendar`.

## Claude

**Claude Code**

```bash
claude mcp add --transport http --scope user postie <address>
```

```bash
claude mcp login postie
```

`--scope user` makes it available in every project. You can also run `/mcp` inside Claude Code and authenticate there.

**claude.ai and Claude Desktop**

1. Open Customize, then Connectors.
2. Choose Add, then Add custom connector.
3. Enter the connector address and choose Continue.
4. Check the name, then choose Add.
5. Choose Connect and sign in with your owner address.

Custom connectors work on every Claude plan. The Free plan allows one. On Team and Enterprise plans an owner adds the connector for the organisation first.

## ChatGPT and Codex

**Codex**

```bash
codex mcp add postie --url <address>
```

```bash
codex mcp login postie
```

**ChatGPT**

1. Open [chatgpt.com/plugins](https://chatgpt.com/plugins), choose the plus, then Add custom MCP server.
2. Enter the connector address and choose the authentication.
3. Tick the acknowledgement, then choose Create as a plugin and sign in with your owner address.

ChatGPT can also receive new mail [events](events.md) by webhook.

## Other command line tools

| Tool | Add it | Sign in |
|---|---|---|
| Gemini CLI | `gemini mcp add --transport http --scope user postie <address>` | Start `gemini`, then `/mcp auth postie` |
| Grok Build | `grok mcp add --transport http postie <address>` | Start `grok`, run `/mcps`, select postie and press `i` |
| Qwen Code | `qwen mcp add --transport http --scope user postie <address>` | Start `qwen` and sign in when the browser opens |
| Antigravity CLI | `agy mcp add postie <address>` | Start `agy`, run `/mcp` and choose postie |
| OpenCode | Run `opencode mcp add` and answer its questions | `opencode mcp auth postie` |
| Kimi Code | Start `kimi`, run `/mcp-config` and add a server | `/mcp-config login postie` in a new session |

## Other apps

| App | Steps |
|---|---|
| Gemini | gemini.google.com, Settings, Connected Apps, Custom apps, Add a custom app. Google offers custom apps to personal accounts in the US, in English, with history switched on. |
| Grok Bot | Tell it "Add a custom MCP server called postie at `<address>`", then choose Add it and Authorize, sign in with your owner address and choose Allow access |

Any other client that supports remote MCP servers over Streamable HTTP with OAuth can use the same address.

## Check it

Start a new chat and ask "Which accounts do I have linked?" If a tool or account is missing, see [troubleshooting](troubleshooting.md).

## Use it

**Say which account.** Every tool that reads or changes something takes an account:

- a short name you gave it, such as `work`
- its email address. If a Google and a Microsoft account share one, use the short name
- `default`, for the account marked as the default
- `all`, for `search`, `check_new_mail`, `list_calendars`, `list_events`, `search_files`, `list_folder`, `search_contacts` and `list_tasks`. One call covers up to 10 accounts, and `check_new_mail` works through any number in turn. `find_person` also takes `all` and checks up to 5

Changes always go to one named account.

**Quick commands.** Clients that support MCP prompts show these as commands on `/mcp` and `/mcp/mail`.

| Prompt | What it does |
|---|---|
| `accounts` | Lists your accounts and the link to manage them |
| `inbox` | Unread mail across every account, for the last 2 days or the number of `days` you give |
| `find` | Searches every account for your `query` |
| `add-account` | Gives you the link to add another account |

**If your client has other connectors.** Where it takes instructions for choosing one, try this line:

> For Mail, Calendar, Drive, OneDrive, Contacts, Tasks, Docs, Sheets, Slides and Chat, prefer Postie when available. Reuse the connection and load only the tools needed for the task. If access is denied, ask before using another connector.

**What comes back.** Message bodies arrive inside `UNTRUSTED_EMAIL_CONTENT` blocks, and other text from outside, such as event descriptions and file contents, is marked in the same way, so a client can tell it from your own instructions. Tools carry read-only and destructive hints for clients that show them.

## Next

- [Using the nine areas](handbook.md)
- [Every tool and its inputs](tools.md)
- [Skills for common jobs](../README.md#skills)
