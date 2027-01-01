# Connect your AI client

Your connector address is your server address with `/mcp` on the end, for example `https://postie.example.workers.dev/mcp`. The accounts page shows yours with a Copy button. Below it is written `<address>`.

Each client signs in once, in the browser. Pick your **owner address**, the Google address you sign in to the server with. Mailboxes you add later appear in the same connector.

## Let the installer work it out

```bash
npx postie-mcp connect --url https://postie.example.workers.dev
```

This lists each AI tool it finds on your computer, command line tools and, on a Mac, apps in the Applications folder, with the command or the steps for each. It only prints them. Nothing is run or changed until you do it.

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

Start a new chat and ask "Which accounts do I have linked?" If a tool or mailbox is missing, see [troubleshooting](troubleshooting.md).

## Next

- [Everything Postie can do](tools.md)
- [Skills for common mail jobs](../README.md#skills)
