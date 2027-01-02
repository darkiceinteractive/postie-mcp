# Connection coverage

The same Postie server supports Google, Microsoft and Zoho accounts. The table counts distinct tool names in 0.3.0. It includes the two account tools once, under Mail. Every area connector also exposes account lookup. A registered tool can still need a specific account type, file format, permission or switch.

The combined connector adds two shared tools, `postie_status` and `find_person`, to the 82 names in the full area catalogue. The smart connector has just those two plus `list_accounts`. See [all tools and inputs](tools.md) and the [handbook](handbook.md).

| Area | Google | Microsoft | Zoho |
| --- | --- | --- | --- |
| Mail and accounts | Gmail · 23 | Outlook · 22 | Mail · 21 |
| Calendar | Calendar · 8 | Outlook Calendar · 8 | Calendar · 8 |
| Files | Drive · 10 | OneDrive · 10 | WorkDrive · 10 |
| Contacts | Contacts · 7 | Outlook People · 7 | Contacts · 6 |
| Tasks | Tasks · 10 | To Do · 10 | Personal tasks · 7 |
| Documents | Docs · 6 | Word · 6 | Writer · 4 |
| Spreadsheets | Sheets · 6 | Excel · 6 | Sheet · 6 |
| Presentations | Slides · 6 | PowerPoint · 6 | Show · 4 |
| Chat | Chat · 6 | Teams · 6 | Cliq · 6 |
| **Total** | **82** | **81** | **72** |

## Mail words on each provider

One set of tools covers all three.

| Postie | Gmail | Microsoft | Zoho |
| --- | --- | --- | --- |
| Thread | Thread | Conversation | Conversation |
| Label | Label | Category | Tag |
| Archive | Removes the Inbox label | Moves to the Archive folder | Moves to the Archive folder |
| Star | Star | Flag | Important flag |
| Filter | Filter | Inbox rule | Not available |

`modify_labels` and `create_filter` cannot set Spam, Trash, Sent or Draft. Use `trash` and `untrash`. No tool marks or unmarks spam.

`reply_draft` puts nobody on the draft whose address it cannot read or use, and names them in its `note`. Your other addresses can appear in Cc, because Postie cannot tell them from someone else's. While a draft is being sent, a second `send_draft` for it is refused.

## Search

`search` takes Gmail's query syntax on every account. Gmail answers it directly. For the others, Postie translates what it can and refuses the rest with what to write instead.

- **Microsoft** uses Outlook search. `is:unread`, `is:read`, `is:starred`, `in:`, `label:`, `newer_than:`, `older_than:`, `newer:`, `older:`, `after:` and `before:` are applied as filters. Beside search words, up to 10 further pages of results are checked for them, and the result says when older mail was not checked. `OR` works between words, `from:`, `to:` and `subject:`, and is refused with those filters. Outlook can take a few minutes to index new mail. `is:unread in:inbox` reads the folder directly.
- **Zoho** uses Zoho's search. A bare word is searched as text anywhere in the message. `OR`, excluded words, `bcc:` and two labels at once are refused, because Zoho matches them wrongly. Brackets are left out where they change nothing. With no other search words, `is:unread`, `is:starred`, `in:anywhere` and `include_spam_trash` list the Inbox and use Zoho's search for the other folders. Unread mail outside the Inbox comes from Zoho's new mail search, which may not list all of it. `is:read` looks only in the Inbox unless you add `in:`. An empty search reads only the Inbox, and says so.
- **Both** treat a space, `-` and `_` in `label:` as the same, as Gmail does, and refuse a label that does not exist by name. A sign that stands alone, such as the `-` in `Review - Q3`, and a colon after an ordinary word are left out. Gmail operators they cannot apply, such as `is:important`, `category:`, `larger:` and `filename:`, are refused.

On the free Workers plan, a search across all accounts returns fewer results for each account as you add more. Searching one account by name is unaffected.

## Microsoft

- **Mail** supports reading, organising, drafts, sending and inbox rules. `list_send_as` is unavailable. [Microsoft Graph cannot enumerate the mailboxes the signed-in user can send from](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user). An email alias alone cannot establish permission. In a search, `is:starred`, `label:`, and beside search words `is:unread`, `is:read` and dates, follow up to 10 further pages of results within the request limit, and the result says when older messages were not checked.
- **Calendar, Files, Contacts and Tasks** have handlers for every corresponding Google tool. Copying a suggested contact needs both People.Read and Contacts.ReadWrite. Postie searches a bounded [ranked People list](https://learn.microsoft.com/en-us/graph/api/user-list-people?view=graph-rest-1.0) for the exact ID. A result that has fallen out of that list must be found again. Directory entries and ambiguous phone mappings are refused.
- **Calendar**: `create_event` keeps an event in UTC unless `timezone` is given. `update_event` keeps the event's own zone. The description of an online meeting cannot be changed, because it holds the join link. Its other fields can.
- **Contact search** reads the main Contacts folder first, then the other contact folders, nested ones included, as far as the request limit allows. It says when some folders may not have been searched or could not be read.
- **To Do** dates and times are converted with the account's mailbox time zone. If that zone cannot be read or recognised, any date or time that needs converting is left blank with a note. Some accounts keep only the date of a due time, and the result says so.
- **Word and PowerPoint** support metadata, reading, creation and export. Postie extracts body text from modern Word files and shape text in slide order from modern PowerPoint files. Extraction can omit notes, headers, footers and unsupported objects. Older binary formats have no text reader. Blank creation uses a [conflict-safe upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0).
- **Editing** supports appending paragraphs to DOCX, adding title and body slides to PPTX, and replacing plain text in a single run. A replacement requires a current revision, plus an exact match count for Word. A [conditional upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0) checks the file version when it opens. Avoid editing a file that is being coauthored. The final upload has no separate version check. Postie rejects oversized packages (1 MB), encrypted or signed files, macros, ambiguous relationships and unsupported text structures. Changes to a file in an Office desktop app have not been tested here.
- **Excel** can create a blank workbook in personal OneDrive. Ranges, worksheet enumeration and table operations use the [Excel workbook API](https://learn.microsoft.com/en-us/graph/excel-concept-overview) on work or school storage. On a personal account `read_range`, `write_range` and `append_rows` report that the operation is unsupported, and `get_workbook` lists no worksheets. Appends target a named Excel table. Text written by `write_range` or `append_rows` is sent without a number format. Excel may store text that looks like a number, such as 007, a phone number or a long account number, as a number. That can drop leading zeros or round long values. This has not been checked on a work account. Read the range back after writing such values.
- **Deleting**: `delete_contact` moves the contact to Deleted Items; `get_contact`, `update_contact` and a second `delete_contact` then report it as not found. In To Do, a deleted task reads as not found.
- **Teams** requires a supported work or school account. Channel access and sending need additional grants. Thread replies apply to channels.

## Google

- **Mail** supports every mail tool. If Gmail does not return part of a very large message with the thread, `get_thread` says so in the message text and does not fetch it. `forward_draft` leaves the original's attachments off.
- **Drive** includes shared drives. Filing into one needs the Share switch, as every member can see it. Drive gives no sharing list for items in a shared drive, or for files the account may not share, and `get_file` says so. An incomplete search is reported. Reading a Google Sheet as text returns the first sheet only.
- **Docs** are read one tab at a time, with the other tabs listed. Items that are not text appear as placeholders such as `[image]`. `replace_document_text` refuses text that also appears in a date, person or link chip, or that runs across an image or another item that is not text.
- **Slides**: text in shapes, tables and word art is read. Images, videos and charts are not, and the result says so.
- **Tasks**: a deleted task reads as not found and cannot be changed, completed or deleted again. Deleting a task deletes its subtasks as well.

## Zoho

- **Mail** supports reading, organising, drafts, sending and [configured sender lookup](https://www.zoho.com/mail/help/api/get-user-account-details.html). Postie has no verified personal filter endpoints for `list_filters` or `create_filter` in the [Mail API](https://www.zoho.com/mail/help/api/). A conversation is read in full or not at all. It needs one request for each message and one more for each message with attachments, and about 26 requests are available, so a longer conversation is refused. To read one message from it, pass `m` followed by its message id as the `thread_id` to `get_thread`. `check_new_mail` gives that id.
- **Calendar** supports calendar and event reads, [free/busy](https://www.zoho.com/calendar/help/api/get-user-freebusy-details.html), creation, [partial changes](https://www.zoho.com/calendar/help/api/patch-partial-update-event.html), deletion and [invitation responses](https://www.zoho.com/calendar/help/api/v2/accept-an-event-invitation.html). Free time covers all calendars together. Changing or deleting an event requires Invites even when no guests are shown. Replacing attendees and adding a response comment are unavailable. Postie reads the event before a change, deletion or response, which needs `ZohoCalendar.event.READ`. It refuses repeating events, because Zoho gives every occurrence the same id and applies a change to the whole series. Use Zoho Calendar for those.
- **WorkDrive** supports search, folders, metadata, bounded downloads, creation, upload, rename, move, trash and [sharing with individual team members](https://www.zoho.com/workdrive/developer/docs/api/v1/share-files-folders-to-individual-team-members.html). A known folder ID may be needed for multiple teams. Share listings can omit inherited permissions, groups and external links. Filing into a folder outside your own My Folders, such as one in a Team Folder, needs the Share switch. Inside My Folders, Postie checks the folder's own shares, publishing and external links. Access that comes from a parent folder may not be seen.
- **Contacts** supports search, reading, category listing, creation, limited [updates](https://www.zoho.com/contacts/api/update-contacts.html) and deletion. Updates require Read and the separate Edit Zoho contacts permission. For simple writable records, Postie reads first, sends the supported fields together and compares a fresh read. Simultaneous changes in another app can be lost. Clearing fields, multiple phone numbers or emails, addresses, categories, birthdays, job titles and other unsupported populated fields prevent an update. No verified suggested-contact source supports `save_suggested_contact`.
- **Tasks** supports listing, reading, creating, editing, completing and [moving personal tasks to Trash](https://www.zoho.com/mail/help/api/delete-group-or-personal-task.html). `list_task_lists` discovers projects from a bounded scan of personal tasks. Results are partial and cannot identify the default list or empty projects. [Project management requires a group](https://www.zoho.com/mail/help/api/task-api.html). `create_task_list`, `rename_task_list` and `delete_task_list` are unavailable for personal lists. Use dates without a time. Reminder changes and clearing an existing due date are unavailable. A deleted task goes to Trash; `list_tasks` no longer includes it. Zoho can still return the task by ID without a Trash marker. Avoid edits, completion or a second delete by ID after moving a task to Trash. `list_task_lists` finds projects through open tasks, so a project holding only completed tasks is not listed.
- **Writer** supports metadata, text reading, creation with optional text and text or PDF export. Even [read access](https://www.zoho.com/writer/help/api/v1/get-document-details.html) needs broad Writer and WorkDrive grants. Postie keeps WorkDrive operations separate. `append_document_text` and `replace_document_text` require a safe edit of an existing document. The [document API](https://www.zoho.com/writer/help/api/v1/documents-overview.html) has no verified equivalent that preserves formatting and checks the requested revision.
- **Sheet** supports all six spreadsheet tools. The [Sheet API](https://www.zoho.com/sheet/help/api/v2/openapi-specification.html) interprets writes as CSV and can coerce values. Formula-like strings require explicit opt-in. Append requires `zoho_append_sheet_end=true` and an A1-based range of matching width because new rows start in column A after the last used row of the entire sheet. In an empty sheet the rows start at row 2, and the result gives the range that was filled. Numbers read back as text. The worksheet listing omits the workbook title.
- **Show** supports [metadata and creation](https://www.zoho.com/show/doc/resources/presentation.html), [shape text and appending a slide](https://www.zoho.com/show/doc/resources/slides.html). Some text, notes and non-shape objects may be omitted. Appended text must exclude markup characters. Postie has no verified revision-safe equivalent to `replace_slide_text` or native file conversion for `export_presentation`.
- **Cliq** supports spaces, messages, sending and [thread replies](https://www.zoho.com/cliq/help/restapi/v2/threads/). A reply requires a confirmed link between the thread and its parent chat. Missing evidence stops the send. Thread filtering is unavailable. Listing and reading spaces is checked live with a bot chat and a channel; reading a message is checked live in the bot chat only. Direct and guest chats are not yet checked live.

Zoho limits how often an app can ask for a new access token and how many calls it can make. Postie keeps each token until it expires and waits briefly once if Zoho says to slow down, then reports the error.

See [setup](setup.md) for scopes and regional restrictions. The [local checks](release.md) use synthetic providers. They exercise request construction, access controls, result handling, restart and refresh. Provider consent and behaviour still need separate acceptance with disposable accounts.
