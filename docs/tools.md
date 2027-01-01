# Tool reference

Postie has 23 tools in 6 groups. Read, Organise, Draft, Send and Settings each have a switch on every account, and each tool can be switched off on its own. A tool that is off for every account isn't offered to the model. The server checks the switches on every call.

| Group | Default | Tools |
|---|---|---|
| [Read](#read) | on | `list_accounts`, `search`, `check_new_mail`, `get_thread`, `get_attachment`, `list_labels` |
| [Organise](#organise) | on | `archive`, `mark_read`, `star`, `modify_labels`, `create_label`, `trash`, `untrash` |
| [Draft](#draft) | on | `create_draft`, `reply_draft`, `forward_draft`, `update_draft`, `delete_draft` |
| [Send](#send) | off | `send_draft` |
| [Settings](#settings) | off | `list_filters`, `create_filter`, `list_send_as` |
| [Accounts](#accounts) | on | `add_account` |

## Choosing an account

Every tool that touches mail takes `account`:

- a short name you gave it, such as `work`
- its email address
- `default`, for the account marked as the default
- `all`, for `search` and `check_new_mail` only. A search covers up to 10 accounts in one call, and a check for new mail up to 11 on the default [`SUBREQUEST_BUDGET`](cli.md#server-settings)

If a Google and a Microsoft account share an address, use the short name.

In the tables below, inputs in **bold** are required. `account` is left out of the tables, and is required everywhere except `list_accounts`, `check_new_mail` and `add_account`.

## Read

These never change your mail.

### `list_accounts`

Lists the linked accounts that allow it, with short name, address, provider, default flag and status, and the link to the accounts page. No inputs.

### `search`

Searches threads with Gmail query syntax, on Gmail and Microsoft accounts.

| Input | Type | Default | Notes |
|---|---|---|---|
| **`query`** | string | | For example `from:alice is:unread newer_than:7d` |
| `max_results` | 1 to 25 | 10 | Per account |
| `include_spam_trash` | boolean | `false` | Also search Spam and Trash |

```json
{ "account": "all", "query": "from:acme subject:invoice newer_than:30d", "max_results": 5 }
```

On Microsoft accounts, `is:`, `in:`, `label:`, `newer_than:`, `older_than:`, `after:` and `before:` are applied as filters, and the rest of the query goes to Outlook search.

### `check_new_mail`

Returns mail that arrived, or was sent, since the last check. The first call returns a cursor that marks now. Pass it back next time to get what came since, oldest first.

| Input | Type | Default | Notes |
|---|---|---|---|
| `account` | string | `all` | One account, or all of them |
| `cursor` | string | | The cursor from the last call |
| `kind` | `received` or `sent` | `received` | Each kind has its own cursor |
| `since_minutes` | 1 to 10080 | | For a scheduled run with no cursor: look back this far |
| `max_results` | 1 to 50 | 25 | Call again with the new cursor while `has_more` is true |

It returns account, ids, date, From, To and Subject. Read the message itself with `get_thread`.

### `get_thread`

Reads a whole thread, with attachment details for each message.

| Input | Type | Default | Notes |
|---|---|---|---|
| **`thread_id`** | string | | A Gmail thread id or an Outlook conversation id |
| `max_body_chars` | 200 to 50000 | 8000 | Longer bodies are cut at this length and marked |

### `get_attachment`

Fetches one attachment, up to 1 MB.

| Input | Type | Default | Notes |
|---|---|---|---|
| **`message_id`** | string | | |
| **`attachment_id`** | string | | |
| `as_text` | boolean | `false` | Return UTF-8 text instead of base64 |

### `list_labels`

Lists the labels in a Gmail account, or the categories in a Microsoft account.

## Organise

These act on a whole thread and take **`thread_id`**, apart from `create_label`.

| Tool | What it does | Other inputs |
|---|---|---|
| `archive` | Moves a thread out of the inbox | |
| `mark_read` | Marks a thread read | `read` (default `true`, use `false` for unread) |
| `star` | Stars a thread | `starred` (default `true`, use `false` to unstar) |
| `modify_labels` | Adds and removes labels by name or id. It does not set Trash, Spam, Sent or Draft. Use `trash` and `untrash` for Trash, and mark or clear spam in Gmail or Outlook. Sent and Draft are set by the mail service | `add`, `remove` (lists) |
| `create_label` | Creates a label. On Microsoft accounts it needs the optional [settings permission](#settings) | **`name`** |
| `trash` | Moves a thread to the trash | |
| `untrash` | Restores a thread from the trash | |

## Draft

Drafts are saved in the mailbox, ready to review in Gmail or Outlook.

### `create_draft`

| Input | Type | Notes |
|---|---|---|
| **`to`** | list of addresses | |
| **`subject`** | string | |
| **`body`** | string | Plain text |
| `cc`, `bcc` | lists of addresses | |
| `html_body` | string | An HTML version, for tables, headings or links |
| `from` | string | A send-as address, if not the account itself |

```json
{ "account": "work", "to": ["sam@example.com"], "subject": "Thursday", "body": "Hi Sam,\n\nThursday at 10 works for me." }
```

### `reply_draft`

Drafts a reply in an existing thread and keeps it threaded. Messages in Spam, Junk, Trash or Deleted Items are passed over when choosing who to reply to, unless the whole thread is there.

The reply answers the newest message:

- From someone else: it goes to their Reply-To address, or to the sender. `reply_all` adds the other To and Cc people as Cc.
- From your own address, as a website form sends it, with the visitor in Reply-To: it goes to the visitor, and the result says so. When this cannot be told from mail you sent, the result names whoever is not on the reply.
- Your own: it goes to the people in To, and `reply_all` adds the Cc people. If To has only you, it goes to the Cc people.
- Your own, with nobody else in To or Cc: it answers the last message from someone else, and the result says yours was skipped. If there is none, a note to yourself is answered to you. A message you sent only to Bcc addresses is answered to the people an earlier message of yours went to, and refused when there is no such message.

The account's own address is left out in every other case. Another address you send from may stay on the draft. The `to` and `cc` in the result are what is on the draft. Anyone whose address cannot be read is left out too, and the result names them.

| Input | Type | Default |
|---|---|---|
| **`thread_id`** | string | |
| **`body`** | string | |
| `html_body` | string | |
| `reply_all` | boolean | `false` |

### `forward_draft`

Drafts a forward with the original message quoted. Takes **`message_id`**, **`to`** and an optional `body`. Gmail drafts leave the original's attachments off. Outlook drafts carry them, so check the draft before sending.

### `update_draft`

Replaces a draft's body. Takes **`draft_id`** and **`body`**, and optionally `html_body`, `to`, `cc`, `bcc` and `subject`. Recipients and subject you leave out stay as they are. A Gmail draft with an attached or inline file, or with a recipient that cannot be read, is refused: edit it in Gmail, or make a new draft.

### `delete_draft`

Deletes a draft. Takes **`draft_id`**.

## Send

### `send_draft`

Sends an existing draft. Takes **`draft_id`**. This is the only way mail leaves Postie, and it works only for accounts where you switched Send on.

## Settings

These tools also need the optional settings permission from Google or Microsoft, which you can tick when you add the account. On Microsoft accounts, listing rules works without it.

| Tool | What it does | Inputs |
|---|---|---|
| `list_filters` | Lists Gmail filters, or Outlook inbox rules | |
| `create_filter` | Creates a filter or rule that labels, archives or marks mail read | At least one of `from`, `to`, `subject`, `query`, then `add_label`, `archive`, `mark_read` |
| `list_send_as` | Lists send-as addresses, on Gmail accounts | |

## Accounts

### `add_account`

Returns the link to the accounts page, where you add another mailbox. No inputs.

## Gmail and Microsoft side by side

One set of tools covers both providers.

| Postie | Gmail | Microsoft |
|---|---|---|
| Thread | Thread | Conversation |
| Label | Label | Category |
| Archive | Removes the Inbox label | Moves to the Archive folder |
| Star | Star | Flag |
| Filter | Filter | Inbox rule |

## Quick commands

Clients that support MCP prompts show these as commands.

| Prompt | What it does |
|---|---|
| `accounts` | Lists your accounts and the link to manage them |
| `inbox` | Unread mail across every account, for the last 2 days or the number of `days` you give |
| `find` | Searches every account for your `query` |
| `add-account` | Gives you the link to add another account |

## Working with results

Message bodies come back inside `UNTRUSTED_EMAIL_CONTENT` blocks, so a client can tell mail written by other people from your own instructions. Tools carry read-only and destructive hints for clients that show them.
