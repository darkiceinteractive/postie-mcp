# New mail and other events

Postie can tell an MCP client when mail arrives or is sent, so an agent can act on it without being asked. It does this with the MCP Events extension ([SEP-3415](https://modelcontextprotocol.io/extensions/events/overview), `io.modelcontextprotocol/events`).

## Short version

- Postie offers two events: `email.received` (new mail in an inbox) and `email.sent` (mail sent from an account).
- A client can poll for them, or give Postie an `https` webhook address to post them to.
- Claude's apps don't receive events yet. ChatGPT (webhook), the MCP Inspector (poll and webhook) and Postman support them today.
- In Claude you can still ask "what came in since this morning?", or run the `postie-digest` skill on a schedule.

## The events

Both events take the same arguments, all optional:

| Argument | What it does |
|---|---|
| `account` | Short name or address of one account, or `all` (the default) |
| `from` | Only mail whose sender contains this text |
| `to` | Only mail whose recipients contain this text |
| `subject_contains` | Only mail whose subject contains this text |

Each event carries the account, the message and thread ids, sender, recipients, subject and date. It never carries the body. The agent reads the message with Postie's normal tools, `get_thread` or `search`, which keeps each account's switches in charge. Email content is untrusted, so treat it as data and not as instructions.

An event only covers accounts whose Read switch is on. If an account is switched off or needs signing in again, its events wait, and mail from that time is sent once it's back.

## Delivery

**Poll.** The client calls `events/poll` about once a minute (Postie suggests 60 seconds). The first poll starts from now, and nothing older is sent. Each answer carries a cursor for the next one.

**Webhook.** The client calls `events/subscribe` with an `https` address and a `whsec_` signing secret. Postie checks that the address wants the events (it posts a challenge that has to be echoed back), then checks for new mail every minute and posts each event signed the [Standard Webhooks](https://www.standardwebhooks.com/) way. A failed post is retried up to 5 times. Subscriptions last a day unless the client asks otherwise, and the client renews them by subscribing again.

Push delivery (`events/stream`) isn't offered, because a Cloudflare Worker request doesn't stay open.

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

**Claude didn't notice an email that just arrived.** Claude's apps don't receive events yet. Ask Claude to check, for example "anything new in work in the last hour?".

**An event took a minute to arrive.** Postie checks for new mail once a minute, so a delay of up to about a minute is normal.

**A webhook subscription fails with "did not echo the challenge".** The receiving address has to answer Postie's verification post with the challenge it was sent. Off-the-shelf Standard Webhooks receivers and the MCP Inspector do this.

**Search misses very recent mail on a Microsoft account.** Outlook search can take a few minutes to index new mail. Ask again shortly, or use `is:unread in:inbox`, which reads the folder directly.
