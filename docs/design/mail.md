# Mail

## Goal

Read and organise mail across linked accounts.
Prepare drafts and send them when the account's Send switch is on.

## Not in scope

- Direct send without a draft, raw MIME tools or blanket mailbox export.
- Adding settings tools where the provider has no matching API.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | Gmail API, `https://gmail.googleapis.com/gmail/v1` | `https://www.googleapis.com/auth/gmail.readonly` | `https://www.googleapis.com/auth/gmail.modify`, `https://www.googleapis.com/auth/gmail.compose`; settings `https://www.googleapis.com/auth/gmail.settings.basic` | Restricted scopes can require verification and a security assessment for a public app. Personal Gmail and Workspace; org policy can block consent. Quota units vary by method. |
| Microsoft | Outlook via Graph, `https://graph.microsoft.com/v1.0` | `Mail.Read`; label and rule lists `MailboxSettings.Read` | `Mail.ReadWrite`, `Mail.Send`; label and rule creation `MailboxSettings.ReadWrite` | Delegated personal and work mailboxes. Tenant consent policy applies. Graph search may lag recent mail. |
| Zoho | Zoho Mail REST, `https://mail.zoho.com/api` and regional equivalents | `ZohoMail.accounts.READ`, `ZohoMail.folders.READ`, `ZohoMail.tags.READ`, `ZohoMail.messages.READ` | `ZohoMail.tags.CREATE`, `ZohoMail.messages.UPDATE`, `ZohoMail.messages.CREATE`, `ZohoMail.messages.DELETE` | Organisation trial verified. Personal and free access and public app review to confirm. Published limit of 30 mail requests per minute; throttle response to confirm. |

Google and Microsoft mail tools are built. Zoho behavior below is the
planned mapping based on observed REST behavior.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `search` | Find messages | read | Yes | Gmail query, Graph search or folder listing, Zoho fielded search with no OR support established. |
| `check_new_mail` | Check received or sent mail | read | Yes | Cursor or recent window. Zoho uses inbox and sent views. |
| `get_thread` | Read a conversation | read | Yes | Gmail thread, Graph conversation, Zoho thread or synthetic single-message key. |
| `get_attachment` | Read bounded bytes or text | read | Yes | Zoho needs the account and folder for attachment reads. |
| `list_labels` | List labels | read | Yes | Gmail labels, Outlook categories and Zoho tags. |
| `archive`, `mark_read`, `star`, `modify_labels` | Organise a thread | organise | No | Outlook works on messages in the conversation. Zoho changes messages by id. |
| `create_label`, `trash`, `untrash` | Add a label or move mail | organise | No | Zoho moves to Trash or Inbox. |
| `create_draft`, `reply_draft`, `forward_draft` | Prepare mail | draft | No | Zoho reply and reply-all drafts work. Forward creates a new draft with quoted content. |
| `update_draft`, `delete_draft` | Revise or discard a draft | draft | No | Zoho replaces the draft and returns the new id. Delete the old one after the replacement exists. |
| `send_draft` | Send a saved draft | send | No | Zoho reads and sends draft fields, then deletes the old draft. Report send success even when cleanup fails. |
| `list_filters`, `list_send_as` | Inspect settings | settings | Yes | Gmail filters and send-as, Graph inbox rules only. No Zoho handlers planned. |
| `create_filter` | Add an inbox rule | settings | No | Gmail and Graph. No Zoho handler planned. |

`list_accounts` and `add_account` are account tools.
The Mail area keeps its established tool names.

## Switch groups and defaults

- Read, Organise and Draft start on.
- Send and Settings start off. The Settings consent bundle is optional.
  Graph can already list rules with its base read grant when Settings is on.
- Graph needs `Mail.Send` for send even when draft permission is already granted.
  Zoho uses `ZohoMail.messages.CREATE` for both drafting and sending.

## Data shapes returned

- Search returns account and thread summaries with ids, sender, subject,
  date, message count and provider fields such as snippet and labels.
  New mail adds message ids, recipients, a cursor and a continuation signal.
- Threads add bounded bodies and attachment metadata. Attachments include
  filename, media type, size and either bounded text or base64.
- Changes return the account, relevant ids and a short outcome.
  Wrap message text and headers as untrusted.

## Request budget notes

- Search uses a list call and may fetch extra metadata per result. The Hub
  lowers results for account `all` and caps the account count.
- Thread reads cap body text per message. Add a common total output cap.
  Attachments have a 1,000,000 byte limit.
- Zoho reads may need folder lookup, message details and attachment calls.
  Charge each fallback after a moved message to the same budget.
- Bound draft reconstruction ahead of send. Never retry an uncertain send
  blindly. Keep the draft when send fails and report cleanup separately.

## Events

Postie already offers `email.received` and `email.sent` through poll and
webhook delivery, plus the `check_new_mail` tool. Gmail also has mailbox
watch with Pub/Sub and history; Graph offers message subscriptions and
folder delta. Zoho Mail has no identified app-registered webhook or delta
feed. Use bounded timestamp polling with seen ids for Zoho.

## Tests

- Existing fakes cover mail through the Hub. Keep scope and switch refusals,
  draft-only send and bounded results covered when moving the rows.
- Zoho fake must cover missing thread ids, folder-scoped reads, moved mail,
  draft replacement, reply-all, oversized attachments and unsupported rules.
- Cover send refusal, failed send, sent with failed cleanup and duplicate
  prevention after an uncertain response.

## Tasks

### Google

- [ ] Register existing Gmail rows under Mail and retain the Settings consent id.
- [ ] Add a shared thread output cap with a truncation note.

### Microsoft

- [ ] Register existing Graph rows under Mail and preserve the separate send scope.

### Zoho

- [ ] Add regional account linking and the shared provider adapter.
- [ ] Add search, thread, attachment and organise handlers against the fake.
- [ ] Add draft reconstruction and send cleanup handling with failure cases.
- [ ] Add bounded inbox and sent polling to the existing mail event path.

## Open questions

- Zoho personal and free mailbox access, public app review, revoke path and
  throttle response are to confirm.
- Do reply headers survive Zoho send and keep replies in the conversation?
  To confirm.
