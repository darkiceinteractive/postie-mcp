# Chat

## Goal

Read recent messages in spaces the linked account can access.
Post a message or reply when that account's Send switch is on.

## Not in scope

- Creating spaces, adding members, editing or deleting posted messages.
- Bots, app-only identity, attachments, reactions or bulk message history.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | Google Chat API, `https://chat.googleapis.com/v1` | `https://www.googleapis.com/auth/chat.spaces.readonly`, `https://www.googleapis.com/auth/chat.messages.readonly` | Send `https://www.googleapis.com/auth/chat.messages.create` | User scopes can require public verification; classification to confirm. Start with Workspace users and spaces they belong to. Personal Gmail API support is to confirm, so personal accounts cannot enable this area initially. |
| Microsoft | Microsoft Teams via Graph, `https://graph.microsoft.com/v1.0` | `Chat.Read`; channel discovery `Team.ReadBasic.All`, `Channel.ReadBasic.All`; channel messages `ChannelMessage.Read.All` | `ChatMessage.Send`, `ChannelMessage.Send` | Delegated work or school Teams. Personal Microsoft accounts cannot use these Graph chat and channel tools. Channel message read requires admin consent; tenant policy applies to other grants. |
| Zoho | Zoho Cliq REST, `https://cliq.zoho.com/api/v2` and regional equivalents to confirm | Candidate `ZohoCliq.Chats.READ`, `ZohoCliq.Channels.READ`; message history grant to confirm | Send scope exact string to confirm | Cliq membership required. Personal or free accounts cannot enable this area until grant and history support are confirmed. App review, rate and history limits to confirm. |

An account with mailbox access may have no chat membership. Keep Chat
unavailable when the account type cannot use the provider API.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `list_chat_spaces` | List joined spaces | chat | Yes | Google spaces; Graph chats and joined teams or channels; Cliq channels and chats to confirm. |
| `get_chat_space` | Read one space's title and type | chat | Yes | Return provider space kind and whether it supports threads. |
| `list_chat_messages` | List recent messages with an optional thread selector | chat | Yes | Google space list; Graph distinguishes chat and channel replies; Cliq history to confirm. |
| `get_chat_message` | Read one message | chat | Yes | Requires space and message ids; Cliq exact route to confirm. |
| `send_chat_message` | Post text to one space | chat_send | No | Use delegated identity. Validate the destination before posting. |
| `reply_chat_message` | Reply in an existing thread | chat_send | No | Google threaded spaces and Teams channel replies. Teams chat reply contract and Cliq threads to confirm. |

## Switch groups and defaults

- Chat read starts on after consent. Send chat messages starts off.
- There is no separate edit group in this first contract. Posting and
  replying are the only writes, both require Send chat messages.
- Keep channel and direct chat grants distinct. A failed channel consent
  should still permit supported direct chats with their own grant.

## Data shapes returned

- Spaces have account, space_id, kind, title, threaded and optional web_link.
- Messages have message_id, space_id, thread_id, parent_id, sender, created,
  edited and untrusted text. Omit unsupported fields or return null.
- Send returns account, destination, message id and timestamp. Include a
  provider error on an uncertain send. Lists carry `truncated` when capped.

## Request budget notes

- Read recent messages from one space per call. Cap page size and bound
  the number of thread pages. Count Teams channel discovery separately.
- Fetch one space or message in one call when its ids are known. Make
  joined team discovery and channel paging spend from the same request cap.
- Require a named account and explicit destination for each send. Budget
  for one destination check and one post. No write fan-out or blind retries.
- Cliq pagination, rate responses and batch endpoints are to confirm.
  Read history only once those limits are established.

## Events

Google Workspace Events can notify for Chat messages where the account and
space support subscriptions. Graph offers change notifications for Teams
chat and channel messages, with resource and consent limits to confirm.
Cliq outgoing hooks exist for configured integrations; change notifications
for delegated user history are to confirm. Treat these as later work and
apply the same read permissions to event delivery.

## Tests

- Cover a personal account refusal, missing channel grant and a direct chat
  that still works with its grant.
- Fake an empty space, deleted messages, threaded reads and pagination caps.
- Check that send stays off after linking and a stale destination refuses
  without posting. Simulate an uncertain send without a second post.
- Cover user text containing markup and provider errors without echoing secrets.

## Tasks

### Google

- [ ] Confirm account eligibility and user scopes for reading messages.
- [ ] Add joined space and message reads with fake paging.
- [ ] Add gated send and thread replies.

### Microsoft

- [ ] Add direct chat reads and explicit personal-account refusal.
- [ ] Add team channel discovery and reads with the extra channel grants.
- [ ] Add gated send and channel replies.

### Zoho

- [ ] Confirm Cliq history, delegated send grants and account coverage.
- [ ] Add space and message reads where supported.
- [ ] Add gated send, and replies if thread semantics are confirmed.

## Open questions

- Google replies use `REPLY_MESSAGE_OR_FAIL` with an existing thread name, so a missing thread never silently starts a new one. Teams direct-chat replies remain unavailable; channel replies use the parent message id.
- Existing linked accounts must relink to establish eligibility: Google uses the hosted-domain claim and Microsoft uses the tenant claim from the sign-in token. Unknown account types remain unavailable.
- Teams chat, channel discovery and send permissions are offered as separate consent bundles; channel reads can require administrator consent.
- Microsoft Graph v1.0 documents replies for channel messages; direct-chat replies are excluded until a supported delegated contract is confirmed. See [chatMessage methods](https://learn.microsoft.com/en-us/graph/api/resources/chatmessage?view=graph-rest-1.0).
- Google documents delegated space and message reads but the account-type eligibility question remains unresolved; keep personal accounts unavailable initially.

- Which Google account types outside Workspace support delegated reads?
  To confirm.
- Which Cliq plans expose message history and provider thread ids?
  To confirm.

