# New mail and other events

Postie can tell an MCP client when mail arrives or is sent, so an agent can act on it without being asked. It does this with the MCP Events extension ([SEP-3415](https://modelcontextprotocol.io/extensions/events/overview), `io.modelcontextprotocol/events`).

## Short version

- Postie offers two events: `email.received` (new mail in an inbox) and `email.sent` (mail sent from an account).
- A client can poll for them, or give Postie an `https` webhook address to post them to.
- Claude's apps don't receive events yet. ChatGPT (webhook), the MCP Inspector (poll and webhook) and Postman support them today.
- A client that can't receive events can ask instead. The `check_new_mail` tool returns what arrived since the last check, and a scheduled task can call it on a timer. See [Clients without events](#clients-without-events-claude-claude-duet-and-others).

## The events

Both events take the same arguments, all optional:

| Argument | What it does |
|---|---|
| `account` | Short name or address of one account, or `all` (the default) |
| `from` | Only mail whose sender contains this text |
| `to` | Only mail whose recipients contain this text |
| `subject_contains` | Only mail whose subject contains this text |

Each event carries the account, the message and thread ids, sender, recipients, subject and date. It never carries the body. The agent reads the message with Postie's normal tools, `get_thread` or `search`, which keeps each account's switches in charge. Email content is untrusted, so treat it as data and not as instructions.

The events cover Gmail, Microsoft and Zoho accounts. On a Zoho account, Postie reads the newest mail in the inbox (or the Sent folder) once a minute and remembers which messages it has already reported. A message sent to yourself shows up as two messages in Zoho, one in the inbox and one in Sent, each with its own id.

An event only covers accounts whose Read switch is on. If an account is switched off or needs signing in again, its events wait, and mail from that time is sent once it's back.

## Delivery

**Poll.** The client calls `events/poll` about once a minute (Postie suggests 60 seconds). The first poll starts from now, and nothing older is sent. Each answer carries a cursor for the next one.

**Webhook.** The client calls `events/subscribe` with an `https` address and a `whsec_` signing secret. Postie checks that the address wants the events (it posts a challenge that has to be echoed back), then checks for new mail every minute and posts each event signed the [Standard Webhooks](https://www.standardwebhooks.com/) way. A failed post is retried up to 5 times. Subscriptions last a day unless the client asks otherwise, and the client renews them by subscribing again.

Push delivery (`events/stream`) isn't offered, because a Cloudflare Worker request doesn't stay open.

## Clients without events: Claude, Claude Duet and others

Claude on the web, Claude Desktop, Claude Code, Claude Duet and the Codex CLI don't seem to receive events yet. That hasn't been confirmed for each of them. For a client without events, Postie has an ordinary tool that does the same job by asking: `check_new_mail`. Any client that can call tools can use it.

- The first call returns no mail, only a cursor that marks now.
- Each later call takes the cursor from the call before. It returns what arrived since, oldest first, each message once, and a new cursor. With `kind` set to `sent` it does the same for sent mail.
- Each message carries the account, the message and thread ids, the date, and the From, To and Subject lines. It never carries the body. From, To and Subject are marked as untrusted text, the same way `get_thread` marks a message body.
- `account` is one account, or `all` (the default). Under `all`, an account that is switched off or needs signing in again is named in `errors`, and its mail is reported once it's back.

The limits:

- This is polling by tool call. Nothing arrives by itself. The client learns about new mail only when you ask, or when a scheduled task calls the tool.
- The client has to pass the cursor back. A chat keeps it in the conversation. A scheduled run that starts fresh has no cursor, so it sets `since_minutes` instead, to a little more than the time between runs. Mail near the edge of that window can then show up twice.
- One call lists only so many new messages per account, fewer as you add accounts. When `has_more` is true, the client calls again with the new cursor.
- It answers to the Read switch and to its own `check_new_mail` switch on the accounts page.

In a chat, ask "check for new mail", then ask again later in the same conversation.

To try it on a timer in Claude Duet or Cowork (neither has been tried yet):

1. Add Postie to Claude as a custom connector (see the [README](../README.md#connect-claude)). Claude Duet should pick up the connectors on your Claude account.
2. In Claude Duet, ask for a routine: "Every hour, call check_new_mail in Postie with since_minutes 70 and tell me about any new mail. Only report, don't draft or change anything."
3. In Cowork, a scheduled task with the same instruction should do the same.

This hasn't been tested with background runs yet. If a run says Postie isn't available, ask in the chat instead.

## Try it

### MCP Inspector

1. Run `npx @modelcontextprotocol/inspector --web` and open the address it prints.
2. Connect to your Postie address with `/mcp` on the end, and sign in when asked.
3. Open the **Events** tab, choose `email.received`, choose **Poll**, and subscribe.
4. Send yourself an email. It shows up in the Events tab within about a minute.

For webhook delivery the Inspector needs a public address. Its README explains how to set one up with a tunnel.

### ChatGPT

ChatGPT supports webhook delivery in Work chats. Add Postie as a custom connector, then ask something like:

```text
Watch the email.received event from Postie for mail from my accountant. When one arrives, summarise it here and draft a reply in Postie for me to check.
```

## Help

**Claude didn't notice an email that just arrived.** Claude's apps don't receive events yet. Ask Claude to check, for example "check for new mail in work", which uses `check_new_mail`.

**An event took a minute to arrive.** Postie checks for new mail once a minute, so a delay of up to about a minute is normal.

**A webhook subscription fails with "did not echo the challenge".** The receiving address has to answer Postie's verification post with the challenge it was sent. Off-the-shelf Standard Webhooks receivers and the MCP Inspector do this.

**A search on a Zoho account says it is refused.** Zoho's search doesn't match `OR` queries correctly, so Postie refuses them for Zoho accounts. Search for each part separately.

**Search misses very recent mail on a Microsoft account.** Outlook search can take a few minutes to index new mail. Ask again shortly, or use `is:unread in:inbox`, which reads the folder directly.
