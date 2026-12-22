# New mail and other events

Postie can notify an MCP client about incoming mail, sent mail and changes to a selected calendar window. It does this with the MCP Events extension ([SEP-3415](https://modelcontextprotocol.io/extensions/events/overview), `io.modelcontextprotocol/events`).

## Short version

- Postie offers `email.received` (new mail), `email.sent` (sent mail) and `calendar.changed` (a changed bounded calendar snapshot).
- All three support polling and signed HTTPS webhooks on a deployed server. The local synthetic preview disables callbacks.
- Check whether your client supports polling, webhooks or both. You can try both delivery methods in the MCP Inspector.
- A client that can't receive events can ask instead. The `check_new_mail` tool returns what arrived since the last check, and a scheduled task can call it on a timer. See [Clients without events](#clients-without-events).

## Calendar changes

Poll a fixed window like this. Keep the returned cursor and pass it in `params.cursor` on subsequent polls.

```json
{
  "jsonrpc": "2.0",
  "id": 1,
  "method": "events/poll",
  "params": {
    "name": "calendar.changed",
    "arguments": {
      "account": "work",
      "calendar_id": "chosen-calendar",
      "start": "2026-12-14T00:00:00+10:00",
      "end": "2026-12-21T00:00:00+10:00"
    }
  }
}
```

Only changes visible to `list_events` can trigger a notification. For example, changes beyond the text shown in an Outlook preview may be invisible. This event does not write to another calendar. Use the [calendar sync skill](../plugins/postie-skills/skills/postie-sync-calendars/SKILL.md) to preview and approve a copy.

`calendar.changed` is available on `/mcp`, `/mcp/all` and `/mcp/calendar`. Use `events/poll`, `events/subscribe` and `events/unsubscribe` with the same calendar arguments. Subscribe using the HTTPS callback and signing secret described below. The first subscription captures a baseline, or resumes a valid cursor. Mail events remain on `/mcp`, `/mcp/all` and `/mcp/mail`.

Provide `arguments` with one explicit account alias or address, one `calendar_id`, and fixed `start` and `end` date-times with offsets. The window must be positive and at most seven days. The first poll reads the calendar and returns a baseline cursor without an event. Later polls use the same arguments and the previous cursor. If the complete snapshot changes, one `calendar.changed` notification asks the client to call `list_events` again. It does not identify the changed event or include its contents. The normal calendar scope and switches apply on every poll. An incomplete or failed read fails the poll rather than advancing the cursor.

The cursor holds hashes and a sequence, not event content. It is bound to the provider, stable account identity, calendar and exact window. Keep it for the next call; a different window needs a new baseline. Retrying the same cursor against an unchanged result produces the same event ID, while successive changes have different IDs even if a snapshot returns to an earlier state. Cursors are stateless and a prior valid cursor can be replayed; the checksum is not an authentication signature. They reveal no event text but should still be treated as private state.

Polling compares snapshots, not provider change logs: changes that happen and reverse between polls can be missed, and changes outside the fixed window are not covered. For an active webhook subscription the server rechecks the bounded window approximately once a minute subject to the shared request budget. Poll-only clients must continue polling. Provider listing limits and any undetectable provider-side truncation also limit completeness. Use `list_events` for details and treat all returned event text as untrusted data.

### Calendar subscription behaviour

Changes produce a signed notice containing a cursor and no event content. Use `list_events` to read the current window. Failed delivery retains the last confirmed cursor and retries with the same webhook ID. After five unsuccessful deliveries refresh the subscription to resume. Removing the subscription stops pending deliveries. Each scan checks the account, calendar, scope and switches. Replacing the linked account requires a new baseline. A complete snapshot is required before advancing the cursor.

The optional `CALENDAR_PUSH=1` setting requires the configured HTTPS `PUBLIC_URL`. Leave it off for a polling-only installation. Google sends hints to `/hooks/calendar/google` for a selected calendar. Microsoft sends mailbox-wide hints to `/hooks/calendar/microsoft`. One remote watch can serve several local subscriptions, and only the subscribed windows are read. Zoho uses the periodic scan. A verified hint can wake a scan early. Untrusted callback data never supplies event contents. Missed notifications, startup and registration failures fall back to polling.

This feature is experimental. The server detaches local listeners immediately. A remote registration may remain until its requested expiry, typically up to one day, and an uncertain registration can temporarily overlap a replacement. The server never copies or edits an event as a result of a push. Repeating items retain provider occurrence and revision fields where available. This is a fixed-window change monitor. It does not maintain a full history or replicate calendars.

## Mail events

Both events take the same arguments, all optional:

| Argument | What it does |
|---|---|
| `account` | Short name or address of one account, or `all` (the default) |
| `from` | Only mail whose sender contains this text |
| `to` | Only mail whose recipients contain this text |
| `subject_contains` | Only mail whose subject contains this text |

Each event carries the account, the message and thread ids, sender, recipients, subject and date. It never carries the body. The agent reads the message with Postie's normal tools, `get_thread` or `search`, which keeps each account's switches in charge. Email content is untrusted, so treat it as data and not as instructions.

The events cover Gmail, Microsoft and Zoho accounts. On a Zoho account, Postie reads the newest mail in the inbox (or the Sent folder) once a minute and remembers which messages it has already reported. A message sent to yourself shows up as two messages in Zoho, one in the inbox and one in Sent, each with its own id.

An event only covers accounts whose Read and `search` switches are on and whose provider grant permits search. If an account is switched off or needs signing in again, its events wait for it to become available again, subject to the replay and listing limits below.

## Delivery

**Poll.** The client calls `events/poll` about once a minute (Postie suggests 60 seconds). The first poll starts from now, and nothing older is sent. Each answer carries a cursor for the next one. With more mailboxes than one call can check (11 fit by default), each poll takes the next ones in turn, and `hasMore` stays true until all of them have had a turn. Poll again at once while it is true. Webhooks do the same, one turn a minute.

**Webhook.** The client calls `events/subscribe` with an HTTPS address and a `whsec_` signing secret. Postie checks a new address for the signed-in owner with a challenge, then checks for new mail every minute and signs each event using [Standard Webhooks](https://www.standardwebhooks.com/). A receiver might accept a post even if its acknowledgement is lost. Deduplicate retries using `webhook-id`. Subscriptions last a day by default. Renew by subscribing again.

**Recovering missed mail.** After five failed attempts at a retryable delivery, Postie queues a signed `gap` notice with the last confirmed cursor. Call `events/poll` with that cursor and the original arguments. Deduplicate recovered events by `eventId`. A redirect is reported as `http_3xx` and is never followed. Responses 410 and 413 reject that delivery permanently.

**Paused subscriptions.** After five failed gap notices or an hour of continuing delivery failures, mail delivery pauses until the client renews. A 410 or 413 for the gap itself pauses delivery immediately and retains the recovery cursor. A paused subscription sends no further mail. Expiry, removal of the owner and the 24-hour failure limit for subscriptions without an expiry still apply. Check the delivery status and fix the receiver before renewing. Postie checks account access again before resuming.

**Account changes and upgrades.** A mail webhook for an alias, address or default account stays tied to the original provider account. If the selector starts pointing elsewhere, the subscription ends. Create a fresh subscription for the intended mailbox. Older named subscriptions without that identity record also need to be recreated on upgrade. An explicit `all` subscription follows the set of permitted accounts. Requests already dispatched may still arrive.

Push delivery (`events/stream`) isn't offered, because a Cloudflare Worker request doesn't stay open.

Mail events are available on `/mcp`, `/mcp/all` and `/mcp/mail`. Each request requires the normal MCP sign-in. A cursor older than the replay window, or a burst beyond a provider listing limit, can miss mail and is marked as truncated; use search to recover it.

## Clients without events

If your client can call tools but doesn't support the MCP Events extension, use `check_new_mail` to check for incoming or sent mail.

- The first call returns no mail, only a cursor that marks now.
- Each later call takes the cursor from the call before. It returns what arrived since, oldest first, each message once, and a new cursor. With `kind` set to `sent` it does the same for sent mail.
- Each message carries the account, the message and thread ids, the date, and the From, To and Subject lines. It never carries the body. From, To and Subject are marked as untrusted text, the same way `get_thread` marks a message body.
- `account` is one account, or `all` (the default). Under `all`, an account that is switched off or needs signing in again is named in `errors`, and its mail is reported once it's back.

The limits:

- This is polling by tool call. Nothing arrives by itself. The client learns about new mail only when you ask, or when a scheduled task calls the tool.
- The client has to pass the cursor back. A chat keeps it in the conversation. A scheduled run that starts fresh has no cursor, so it sets `since_minutes` instead, to a little more than the time between runs. Mail near the edge of that window can then show up twice.
- One call lists only so many new messages per account, fewer as you add accounts. When `has_more` is true, the client calls again with the new cursor.
- With more accounts than one call can check (11 fit by default), each call takes the next ones in turn. `has_more` stays true until all of them have had a turn, so an empty answer with `has_more` set does not mean there is no new mail.
- It answers to the Read switch and to its own `check_new_mail` switch on the accounts page.

In a chat, ask "check for new mail", then ask again later in the same conversation.

If your client supports scheduled tasks, you can try an hourly check.

1. [Connect Postie](setup.md#part-6-connect-a-client) and confirm that the scheduled task has access to the connector.
2. Schedule a task such as "Every hour, call `check_new_mail` in Postie with `since_minutes` set to 70 and tell me about any new mail. Only report, don't draft or change anything."

This hasn't been tested with background runs yet. If a run says Postie isn't available, ask in the chat instead.

## Try it

### MCP Inspector

1. Run `npx @modelcontextprotocol/inspector --web` and open the address it prints.
2. Connect to your Postie address with `/mcp` on the end, and sign in when asked.
3. Open the **Events** tab, choose `email.received`, choose **Poll**, and subscribe.
4. Send yourself an email. It shows up in the Events tab within about a minute.

For webhook delivery the Inspector needs a public address. Its README explains how to set one up with a tunnel.

### Clients with webhook support

If your chat client supports MCP event subscriptions over HTTPS, add Postie as a custom connector and try this request.

```text
Watch the email.received event from Postie for mail from my accountant. When one arrives, summarise it here and draft a reply in Postie for me to check.
```

## Help

**My client missed an email that just arrived.** Check whether your client has an active event subscription. To check the last ten minutes without a cursor, call `check_new_mail` with `account` set to the mailbox alias and `since_minutes` set to `10`.

**An event took a minute to arrive.** Postie checks for new mail once a minute, so a delay of up to about a minute is normal.

**A webhook subscription fails with "did not echo the challenge".** The receiving address has to answer Postie's verification post with the challenge it was sent. Off-the-shelf Standard Webhooks receivers and the MCP Inspector do this.

**A search on a Zoho account says it is refused.** Zoho's search doesn't match `OR` queries correctly, so Postie refuses them for Zoho accounts. Search for each part separately.

**Search misses very recent mail on a Microsoft account.** Outlook search can take a few minutes to index new mail. Ask again shortly, or use `is:unread in:inbox`, which reads the folder directly.
