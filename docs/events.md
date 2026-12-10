# New mail and other events

People often ask whether Postie can tell Claude when mail arrives or is sent, so Claude acts on it without being asked. This page covers what works today, what doesn't yet, and why.

## Short version

Postie answers when Claude asks. It doesn't push "new mail" into a chat, because the Claude apps don't yet show anything a connector sends on its own. You can still get close to it:

- Ask Claude for a digest when you want one, or run the `postie-digest` skill on a schedule.
- Ask "what came in since this morning?" and Claude searches every account with `newer_than:` or `after:`.
- Leave new-mail alerts to your phone and mail apps, and use Claude to deal with what came in.

## What works today

### Ask for it

Postie's `search` tool takes Gmail-style dates on both Gmail and Microsoft accounts, so these all work across every account at once:

- "What's new in my inboxes today?"
- "Anything unread from the last 2 hours?"
- "What did I send this week that hasn't had a reply?" (the `postie-follow-ups` skill)

### Run a digest on a schedule

In Claude Code you can run a skill on a timer. With the [skills](../README.md#skills) installed, set up a scheduled task that runs:

```text
Give me my morning mail digest using the postie-digest skill.
```

The digest skill only reads. In a scheduled run it never drafts, sends or changes anything, and it lists any account that needs signing in again. See the Claude Code documentation on scheduled tasks for how to set the time.

## What doesn't work yet, and why

### Push from Postie into a chat

The protocol Claude uses to talk to Postie (MCP) lets a server tell a client that something changed. claude.ai, Claude Desktop and Claude Code don't pass those messages to the model in a chat today, so Postie sending one wouldn't make Claude do anything.

MCP has an events extension that is designed for this. Once Claude's apps support it, Postie can add "mail received" and "mail sent" events. You can follow it in the [MCP specification](https://modelcontextprotocol.io/specification).

### Claude Code channels

Claude Code has a preview feature called channels that does put outside events into a running session. It needs a small program running on your own computer, started with the session, so a server like Postie can't be a channel by itself. A local Postie channel is possible later. If you'd use it, [ask for it](https://github.com/darkiceinteractive/postie/issues/new?template=feature_request.yml).

## What it would take on Postie's side

For anyone thinking of contributing, both providers can tell a server when mail arrives:

- **Gmail:** `users.watch` sends a notice to a Google Cloud Pub/Sub topic. The watch has to be renewed at least every 7 days, and the notice only carries a history id, so Postie would call `history.list` to see what changed. Delivery isn't guaranteed, so a regular check is still needed as a backstop.
- **Microsoft Graph:** a change notification subscription on the inbox. It lasts at most just under 7 days and has to be renewed, the server has to answer a validation request when it's created, and each notice has to be answered within 3 seconds.

Postie would receive these on its Worker, keep what changed in your Cloudflare account, and renew the subscriptions on a schedule. The open question is where the event goes: a `whats_new` tool Claude can call, an alert to a chat app, or a Claude Code channel. If you have a view, add it to a [feature request](https://github.com/darkiceinteractive/postie/issues/new?template=feature_request.yml).

## Help

**Claude didn't notice an email that just arrived.** That's expected. Ask Claude to check, for example "anything new in work in the last hour?".

**The scheduled digest says an account needs signing in again.** Open your Postie address in a browser and add that account again.

**Search misses very recent mail on a Microsoft account.** Outlook search can take a few minutes to index new mail. Ask again shortly, or use `is:unread in:inbox`, which reads the folder directly.
