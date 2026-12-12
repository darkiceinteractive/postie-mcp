# Files

## Goal

Find, list and read files across linked storage accounts.
Create folders, upload and organise files. Share with named recipients when enabled.

## Not in scope

- Permanent deletion, public links or editing native document content.
- Large uploads or copying files between accounts.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | Google Drive API, `https://www.googleapis.com/drive/v3` | `https://www.googleapis.com/auth/drive.readonly` | `https://www.googleapis.com/auth/drive` | Both restricted; public verification and assessment may apply. Personal and Workspace. Admin policy and shared drive membership limit access. |
| Microsoft | OneDrive via Graph, `https://graph.microsoft.com/v1.0` | `Files.Read` | `Files.ReadWrite` | Delegated personal and work drives. Tenant consent and sharing policy apply. Current handlers use the linked user's drive. |
| Zoho | WorkDrive REST, `https://www.zohoapis.com/workdrive/api/v1` and regional equivalents | `WorkDrive.users.READ`, `WorkDrive.team.READ`, `WorkDrive.teamfolders.READ`, `WorkDrive.files.READ`, `ZohoFiles.files.READ`, `ZohoSearch.securesearch.READ` | `WorkDrive.files.CREATE`, `WorkDrive.files.UPDATE`; share `WorkDrive.files.sharing.CREATE` | WorkDrive team required for this design. Mail-only and free access, review and endpoint coverage for these grants to confirm. Download host varies by region. |

Drive and OneDrive tool rows exist. Keep the separate native document areas
for edits. The narrower Google `https://www.googleapis.com/auth/drive.file`
grant does not list arbitrary files already in the user's drive.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `search_files` | Find files by words | files | Yes | Drive search, OneDrive search, Zoho secure search mapping to confirm. |
| `list_folder` | List children | files | Yes | Root or a named folder. Zoho team folder root mapping to confirm. |
| `get_file` | Read metadata and permissions | files | Yes | Map provider roles and keep permission visibility limits. |
| `read_file` | Return text or base64 | files | Yes | Drive exports native files as text, CSV or PDF. OneDrive downloads stored bytes. Zoho native export formats to confirm. |
| `create_folder` | Add a folder | files_edit | No | Use provider folder creation. |
| `upload_file` | Upload a new file | files_edit | No | Keep create-only behavior for duplicate names. |
| `rename_file` | Rename one item | files_edit | No | Use item update. |
| `move_file` | Move one item | files_edit | No | Move within the linked drive. |
| `trash_file` | Move an item to trash | files_edit | No | Drive trash flag; OneDrive recycle bin. Zoho behavior and scope to confirm. |
| `share_file` | Grant reader or writer access | share | No | Drive permission creation, Graph invite, Zoho recipient sharing to confirm. |

## Switch groups and defaults

- Files and File changes start on when allowed.
- Share starts off. Sharing remains named-recipient only.
- Search and root folder listing can use `all`. Mutations name one account.

## Data shapes returned

- File has id, name, kind, MIME type, size, created, modified, parent_id,
  web_link, shared, owned_by_me and owner.
- Detail adds bounded sharing entries with type, role and who.
- Reads add account, file_id, name, MIME type, actual size, export format
  when applicable and either untrusted text or base64.
- Share returns file id, recipients, role and notification status.
  Lists include account and a continuation hint when more items exist.

## Request budget notes

- Search and folder listing return bounded pages. Keep the provider's
  continuation signal and add `truncated` when the output stops at a cap.
- Count metadata, permission lookup, redirects, and download or export.
  File content is capped at 1,000,000 bytes, including streamed downloads
  with missing or inaccurate size headers.
- Folder creation, rename and trash usually need one call. A Drive move
  can need a parent lookup. A OneDrive upload can open a session and then
  write the bytes.
- Count Drive permission creation per recipient. Graph can invite multiple
  recipients in one request; bound the list and report partial failures.
  Confirm WorkDrive batches before relying on them.

## Events

Drive supports change feeds and watch channels. Graph offers drive item
delta, and subscription coverage depends on the drive type. WorkDrive has
a change feed; cursor, deletion and push behavior are to confirm. Area events
should report ids and metadata, with content fetched through gated tools.

## Tests

- Fake coverage should exercise duplicate names, search and list caps,
  permission refusal, redirect handling and oversize metadata and streams.
- Cover mixed-provider fan-out and preserving the other account's result
  when one drive has no permission.
- Zoho fake needs no WorkDrive team, download routing and partial sharing.

## Tasks

### Google

- [ ] Register existing Drive rows and isolate Drive fake routes.
- [ ] Add cursor-based Drive changes in the events branch.

### Microsoft

- [ ] Register existing OneDrive rows and isolate OneDrive fake routes.
- [ ] Add Graph delta handling in the events branch.

### Zoho

- [ ] Resolve the WorkDrive team and folders, then add search and metadata reads.
- [ ] Add bounded downloads and file changes after checking trash behavior.
- [ ] Add recipient sharing with the Share gate and partial outcomes.

## Open questions

- Which WorkDrive plans and team types expose the required endpoints?
  To confirm.
- Which native files can be exported in a single call on WorkDrive? To confirm.
