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

## Microsoft

- **Mail** supports reading, organising, drafts, sending and inbox rules. `list_send_as` is unavailable. [Microsoft Graph cannot enumerate the mailboxes the signed-in user can send from](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user). An email alias alone cannot establish permission.
- **Calendar, Files, Contacts and Tasks** have handlers for every corresponding Google tool. Copying a suggested contact needs both People.Read and Contacts.ReadWrite. Postie searches a bounded [ranked People list](https://learn.microsoft.com/en-us/graph/api/user-list-people?view=graph-rest-1.0) for the exact ID. A result that has fallen out of that list must be found again. Directory entries and ambiguous phone mappings are refused.
- **Word and PowerPoint** support metadata, reading, creation and export. Postie extracts body text from modern Word files and shape text in slide order from modern PowerPoint files. Extraction can omit notes, headers, footers and unsupported objects. Older binary formats have no text reader. Blank creation uses a [conflict-safe upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0).
- **Editing** supports appending paragraphs to DOCX, adding title and body slides to PPTX, and replacing plain text in a single run. A replacement requires a current revision, plus an exact match count for Word. A [conditional upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0) checks the file version when it opens. Avoid editing a file that is being coauthored. The final upload has no separate version check. Postie rejects oversized packages (1 MB), encrypted or signed files, macros, ambiguous relationships and unsupported text structures. Changes to a file in an Office desktop app have not been tested here.
- **Excel** can create a blank workbook in personal OneDrive. Ranges, worksheet enumeration and table operations use the [Excel workbook API](https://learn.microsoft.com/en-us/graph/excel-concept-overview) on work or school storage. On a personal account `read_range`, `write_range` and `append_rows` report that the operation is unsupported, and `get_workbook` lists no worksheets. Appends target a named Excel table.
- **Deleting**: `delete_contact` moves the contact to Deleted Items; `get_contact` then reports it as not found. In To Do, a deleted task reads as not found.
- **Teams** requires a supported work or school account. Channel access and sending need additional grants. Thread replies apply to channels.

## Google

- **Tasks**: a deleted task reads as not found.

## Zoho

- **Mail** supports reading, organising, drafts, sending and [configured sender lookup](https://www.zoho.com/mail/help/api/get-user-account-details.html). Postie has no verified personal filter endpoints for `list_filters` or `create_filter` in the [Mail API](https://www.zoho.com/mail/help/api/).
- **Calendar** supports calendar and event reads, [free/busy](https://www.zoho.com/calendar/help/api/get-user-freebusy-details.html), creation, [partial changes](https://www.zoho.com/calendar/help/api/patch-partial-update-event.html), deletion and [invitation responses](https://www.zoho.com/calendar/help/api/v2/accept-an-event-invitation.html). Free time covers all calendars together. Changing or deleting an event requires Invites even when no guests are shown. Replacing attendees and adding a response comment are unavailable.
- **WorkDrive** supports search, folders, metadata, bounded downloads, creation, upload, rename, move, trash and [sharing with individual team members](https://www.zoho.com/workdrive/developer/docs/api/v1/share-files-folders-to-individual-team-members.html). A known folder ID may be needed for multiple teams. Share listings can omit inherited permissions, groups and external links.
- **Contacts** supports search, reading, category listing, creation, limited [updates](https://www.zoho.com/contacts/api/update-contacts.html) and deletion. Updates require Read and the separate Edit Zoho contacts permission. For simple writable records, Postie reads first, sends the supported fields together and compares a fresh read. Simultaneous changes in another app can be lost. Clearing fields, multiple phone numbers or emails, addresses, categories, birthdays, job titles and other unsupported populated fields prevent an update. No verified suggested-contact source supports `save_suggested_contact`.
- **Tasks** supports listing, reading, creating, editing, completing and [moving personal tasks to Trash](https://www.zoho.com/mail/help/api/delete-group-or-personal-task.html). `list_task_lists` discovers projects from a bounded scan of personal tasks. Results are partial and cannot identify the default list or empty projects. [Project management requires a group](https://www.zoho.com/mail/help/api/task-api.html). `create_task_list`, `rename_task_list` and `delete_task_list` are unavailable for personal lists. Use dates without a time. Reminder changes and clearing an existing due date are unavailable. A deleted task goes to Trash; `get_task` by id still returns it; `list_tasks` no longer includes it. `list_task_lists` finds projects through open tasks, so a project holding only completed tasks is not listed.
- **Writer** supports metadata, text reading, creation with optional text and text or PDF export. Even [read access](https://www.zoho.com/writer/help/api/v1/get-document-details.html) needs broad Writer and WorkDrive grants. Postie keeps WorkDrive operations separate. `append_document_text` and `replace_document_text` require a safe edit of an existing document. The [document API](https://www.zoho.com/writer/help/api/v1/documents-overview.html) has no verified equivalent that preserves formatting and checks the requested revision.
- **Sheet** supports all six spreadsheet tools. The [Sheet API](https://www.zoho.com/sheet/help/api/v2/openapi-specification.html) interprets writes as CSV and can coerce values. Formula-like strings require explicit opt-in. Append requires `zoho_append_sheet_end=true` and an A1-based range of matching width because new rows start in column A after the last used row of the entire sheet. In an empty sheet the rows start at row 2, and the result gives the range that was filled. Numbers read back as text. The worksheet listing omits the workbook title.
- **Show** supports [metadata and creation](https://www.zoho.com/show/doc/resources/presentation.html), [shape text and appending a slide](https://www.zoho.com/show/doc/resources/slides.html). Some text, notes and non-shape objects may be omitted. Appended text must exclude markup characters. Postie has no verified revision-safe equivalent to `replace_slide_text` or native file conversion for `export_presentation`.
- **Cliq** supports spaces, messages, sending and [thread replies](https://www.zoho.com/cliq/help/restapi/v2/threads/). A reply requires a confirmed link between the thread and its parent chat. Missing evidence stops the send. Thread filtering is unavailable. Listing and reading spaces is checked live with a bot chat and a channel; reading a message is checked live in the bot chat only. Direct and guest chats are not yet checked live.

See [setup](setup.md) for scopes and regional restrictions. The [local checks](release.md) use synthetic providers. They exercise request construction, access controls, result handling, restart and refresh. Provider consent and behaviour still need separate acceptance with disposable accounts.
