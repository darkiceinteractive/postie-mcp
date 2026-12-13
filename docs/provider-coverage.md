# Connection coverage

The same Postie server supports Google, Microsoft and Zoho accounts. The table counts distinct tool names in the local alpha. It includes the two account tools once, under Mail. Every area connector also exposes account lookup. A registered tool can still need a specific account type, file format, permission or switch.

| Area | Google | Microsoft | Zoho |
| --- | --- | --- | --- |
| Mail and accounts | Gmail · 23 | Outlook · 22 | Mail · 21 |
| Calendar | Calendar · 8 | Outlook Calendar · 8 | Calendar · 8 |
| Files | Drive · 10 | OneDrive · 10 | WorkDrive · 10 |
| Contacts | Contacts · 7 | Outlook People · 7 | Contacts · 5 |
| Tasks | Tasks · 10 | To Do · 10 | Personal tasks · 7 |
| Documents | Docs · 6 | Word · 4 | Writer · 4 |
| Spreadsheets | Sheets · 6 | Excel · 6 | Sheet · 6 |
| Presentations | Slides · 6 | PowerPoint · 4 | Show · 4 |
| Chat | Chat · 6 | Teams · 6 | Cliq · 6 |
| **Total** | **82** | **77** | **71** |

## Microsoft

- **Mail** supports reading, organising, drafts, sending and inbox rules. `list_send_as` is unavailable. [Microsoft Graph cannot enumerate the mailboxes the signed-in user can send from](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user). An email alias alone cannot establish permission.
- **Calendar, Files, Contacts and Tasks** have handlers for every corresponding Google tool. Copying a suggested contact needs both People.Read and Contacts.ReadWrite. Postie searches a bounded [ranked People list](https://learn.microsoft.com/en-us/graph/api/user-list-people?view=graph-rest-1.0) for the exact ID. A result that has fallen out of that list must be found again. Directory entries and ambiguous phone mappings are refused.
- **Word and PowerPoint** support metadata, reading, blank creation and export. Postie extracts body text from modern Word files and shape text in slide order from modern PowerPoint files. Extraction can omit notes, headers, footers and unsupported objects. Older binary formats have no text reader. Blank creation uses a [conflict-safe upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0).
- **Word and PowerPoint editing** still needs a safe way to preserve existing content and reject stale changes. [Graph can upload replacement file contents](https://learn.microsoft.com/en-us/graph/api/driveitem-put-content?view=graph-rest-1.0). Postie has no general round-trip editor for existing files. `append_document_text`, `replace_document_text`, `append_slide` and `replace_slide_text` are unavailable.
- **Excel** can create a blank workbook in personal OneDrive. Ranges, worksheet enumeration and table operations use the [Excel workbook API](https://learn.microsoft.com/en-us/graph/excel-concept-overview) on work or school storage. Appends target a named Excel table.
- **Teams** requires a supported work or school account. Channel access and sending need additional grants. Thread replies apply to channels.

## Zoho

- **Mail** supports reading, organising, drafts, sending and [configured sender lookup](https://www.zoho.com/mail/help/api/get-user-account-details.html). Postie has no verified personal filter endpoints for `list_filters` or `create_filter` in the [Mail API](https://www.zoho.com/mail/help/api/).
- **Calendar** supports calendar and event reads, [free/busy](https://www.zoho.com/calendar/help/api/get-user-freebusy-details.html), creation, [partial changes](https://www.zoho.com/calendar/help/api/patch-partial-update-event.html), deletion and [invitation responses](https://www.zoho.com/calendar/help/api/v2/accept-an-event-invitation.html). Free time covers all calendars together. Changing or deleting an event requires Invites even when no guests are shown. Replacing attendees and adding a response comment are unavailable.
- **WorkDrive** supports search, folders, metadata, bounded downloads, creation, upload, rename, move, trash and [sharing with individual team members](https://www.zoho.com/workdrive/developer/docs/api/v1/share-files-folders-to-individual-team-members.html). A known folder ID may be needed for multiple teams. Share listings can omit inherited permissions, groups and external links.
- **Contacts** supports search, reading, category listing, creation and deletion. The [documented update](https://www.zoho.com/contacts/api/update-contacts.html) returned application errors during earlier regional trials. `update_contact` stays unavailable pending a confirmed change and readback. No verified suggested-contact source supports `save_suggested_contact`.
- **Tasks** supports listing, reading, creating, editing, completing and deleting personal tasks. `list_task_lists` discovers projects from a bounded scan of personal tasks. Results are partial and cannot identify the default list or empty projects. [Project management requires a group](https://www.zoho.com/mail/help/api/task-api.html). `create_task_list`, `rename_task_list` and `delete_task_list` are unavailable for personal lists. Use dates without a time. Reminder changes and clearing an existing due date are unavailable.
- **Writer** supports metadata, text reading, blank creation and text or PDF export. Even [read access](https://www.zoho.com/writer/help/api/v1/get-document-details.html) needs broad Writer and WorkDrive grants. Postie keeps WorkDrive operations separate. `append_document_text` and `replace_document_text` require a safe edit of an existing document. The [document API](https://www.zoho.com/writer/help/api/v1/documents-overview.html) has no verified equivalent that preserves formatting and checks the requested revision.
- **Sheet** supports all six spreadsheet tools. The [Sheet API](https://www.zoho.com/sheet/help/api/v2/openapi-specification.html) interprets writes as CSV and can coerce values. Formula-like strings require explicit opt-in. Append requires `zoho_append_sheet_end=true` and an A1-based range of matching width because new rows start in column A after the last used row of the entire sheet. The worksheet listing omits the workbook title.
- **Show** supports [metadata and creation](https://www.zoho.com/show/doc/resources/presentation.html), [shape text and appending a slide](https://www.zoho.com/show/doc/resources/slides.html). Some text, notes and non-shape objects may be omitted. Appended text must exclude markup characters. Postie has no verified revision-safe equivalent to `replace_slide_text` or native file conversion for `export_presentation`.
- **Cliq** supports spaces, messages, sending and [thread replies](https://www.zoho.com/cliq/help/restapi/v2/threads/). A reply requires a confirmed link between the thread and its parent chat. Missing evidence stops the send. Thread filtering is unavailable.

See [setup](setup.md) for scopes and regional restrictions. The [local checks](release.md) use synthetic providers. They exercise request construction, access controls, result handling, restart and refresh. Provider consent and behaviour still need separate acceptance with disposable accounts.
