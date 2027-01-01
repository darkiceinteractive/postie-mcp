# New mail and other events

Postie can tell an MCP client when mail arrives or is sent, so an agent can act on it without being asked. It does this with the MCP Events extension ([SEP-3415](https://modelcontextprotocol.io/extensions/events/overview), `io.modelcontextprotocol/events`).

## Short version

- Postie offers two events: `email.received` (new mail in an inbox) and `email.sent` (mail sent from an account).
- A client can poll for them, or give Postie an `https` webhook address to post them to.
- Claude Code supports poll delivery (in beta), and ChatGPT, OpenClaw and Hermes Agent support webhooks. The [official support matrix](https://modelcontextprotocol.io/extensions/client-matrix) has the current list.
- Any other client can ask instead. The `check_new_mail` tool returns what arrived since the last check, and a scheduled task can call it on a timer. See [Clients without events](#clients-without-events).

## The events

Both events take the same arguments, all optional:

| Argument | What it does |
|---|---|
| `account` | Short name or address of one account, or `all` (the default) |
| `from` | Only mail whose sender contains this text |
| `to` | Only mail whose recipients contain this text |
| `subject_contains` | Only mail whose subject contains this text |

Each event carries the account, the message and thread ids, sender, recipients, subject and date. It never carries the body. The agent reads the message with Postie's normal tools, `get_thread` or `search`, which keeps each account's switches in charge. Email content is untrusted, so treat it as data and not as instructions.

An event only covers accounts whose Read switch and `search` tool are on. If an account is switched off or needs signing in again, its events wait, and mail from up to the last 7 days is sent once it's back. Polling for one account by name gives an error while that account is off.

## Delivery

**Poll.** The client calls `events/poll` about once a minute (Postie suggests 60 seconds). The first poll starts from now, and nothing older is sent. Each answer carries a cursor for the next one.

**Webhook.** The client calls `events/subscribe` with an `https` address and a `whsec_` signing secret. Postie checks that the address wants the events (it posts a challenge that has to be echoed back), then checks for new mail every minute and posts each event signed the [Standard Webhooks](https://www.standardwebhooks.com/) way. Each post is tried up to 5 times. Subscriptions last a day unless the client asks otherwise, and the client renews them by subscribing again.

Postie delivers by poll and webhook. It doesn't offer push delivery (`events/stream`).

## Clients without events

For a client without events, Postie has an ordinary tool that does the same job by asking: `check_new_mail`. Any client that can call tools can use it.

- The first call returns no mail, only a cursor that marks now, unless you set `since_minutes`.
- Each later call takes the cursor from the call before. It returns what arrived since, oldest first, each message once, and a new cursor. With `kind` set to `sent` it does the same for sent mail.
- Each message carries the account, the message and thread ids, the date, and the From, To and Subject lines. It never carries the body. From, To and Subject are marked as untrusted text, the same way `get_thread` marks a message body.
- `account` is one account, or `all` (the default). Under `all`, an account that is switched off or needs signing in again is named in `errors`, and its mail from up to the last 7 days is reported once it's back.

How it behaves:

- The client learns about new mail when you ask, or when a scheduled task calls the tool.
- The client has to pass the cursor back. A chat keeps it in the conversation. A scheduled run that starts fresh has no cursor, so it sets `since_minutes` instead, to a little more than the time between runs. Mail near the edge of that window can then show up twice.
- On the default settings `all` covers up to 11 accounts. With more, name one at a time or raise [`SUBREQUEST_BUDGET`](cli.md#server-settings). The same goes for events, and webhook subscriptions share that limit.
- One call lists only so many new messages per account, fewer as you add accounts. When `has_more` is true, the client calls again with the new cursor.
- It answers to the Read switch and to its own `check_new_mail` switch on the accounts page.

In a chat, ask "check for new mail", then ask again later in the same conversation.

To run it on a timer, [connect Postie](clients.md) to a client that has scheduled tasks and give it an instruction like this:

```text
Every hour, call check_new_mail in Postie with since_minutes 70 and tell me about any new mail. Only report, don't draft or change anything.
```

## Try it

### MCP Inspector

1. Run `npx @modelcontextprotocol/inspector --web` and open the address it prints.
2. Connect to your Postie address with `/mcp` on the end, and sign in when asked.
3. Open the **Events** tab, choose `email.received`, choose **Poll**, and subscribe.
4. Send yourself an email. It shows up in the Events tab within about a minute.

For webhook delivery the Inspector needs a public address. Its README explains how to set one up with a tunnel.

### Claude Code

Events are in public beta in Claude Code, from version 2.1.345, on Pro, Max and Ultra plans. Add Postie with `claude mcp add` (see the [client guide](clients.md#claude)), then start a session with events turned on:

```bash
CLAUDE_CODE_EXPERIMENTAL_MCP_EVENTS=1 claude
```

Ask which MCP events it can subscribe to, then name one, for example "Subscribe to email.received for work". The [Claude Code documentation](https://code.claude.com/docs/en/mcp#mcp-events) lists what else it needs.

### ChatGPT

ChatGPT supports webhook delivery in Work chats. Add Postie as a custom connector, then ask something like:

```text
Watch the email.received event from Postie for mail from my accountant. When one arrives, summarise it here and draft a reply in Postie for me to check.
```

## Help

**My AI didn't notice an email that just arrived.** The client may not support events, or isn't subscribed. Ask it to check, for example "check for new mail in work", which uses `check_new_mail`.

**An event took a minute to arrive.** Postie checks for new mail once a minute, so a delay of up to about a minute is normal.

**A webhook subscription fails with "did not echo the challenge".** The receiving address has to answer Postie's verification post with the challenge it was sent. Off-the-shelf Standard Webhooks receivers and the MCP Inspector do this.

**Search misses very recent mail on a Microsoft account.** Outlook search can take a few minutes to index new mail. Ask again shortly, or use `is:unread in:inbox`, which reads the folder directly.
