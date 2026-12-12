# Sheets

## Goal

Read a bounded range of cells from a workbook.
Create a workbook or write a rectangle while preserving neighboring cells.

## Not in scope

- Pivot tables, charts, macros, format editing or cross-workbook updates.
- Granting other people access. That remains in the Files area.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | Google Sheets API, `https://sheets.googleapis.com/v4`; Drive export, `https://www.googleapis.com/drive/v3` | `https://www.googleapis.com/auth/spreadsheets.readonly`; Drive export `https://www.googleapis.com/auth/drive.readonly` | `https://www.googleapis.com/auth/spreadsheets` | Sheets scopes are sensitive and Drive read is restricted. Public review may apply. Personal and Workspace. Range and request quotas apply. |
| Microsoft | Excel workbook and drive items via Graph, `https://graph.microsoft.com/v1.0` | `Files.ReadWrite` for workbook operations; `Files.Read` for drive metadata or export | `Files.ReadWrite` | Graph Excel workbook endpoints are for work or school storage; personal OneDrive has file operations only. Tenant consent policy applies. Check representation and workbook size limits for each operation. |
| Zoho | Zoho Sheet REST, `https://sheet.zoho.com/api/v2` and regional equivalents to confirm | `ZohoSheet.dataAPI.READ` (to confirm per endpoint) | `ZohoSheet.dataAPI.UPDATE`, `ZohoSheet.dataAPI.CREATE` (to confirm per endpoint) | Personal and work entitlements, review and numeric limits to confirm. Verify range and export support before enabling. |

A provider may require a write grant for reads. The Hub still treats a range
read as read-only and enforces Postie's group for each actual operation.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `get_workbook` | List sheets and workbook details | sheets | Yes | Google metadata; Graph work workbook tabs and personal file metadata; Zoho to confirm. |
| `read_range` | Read one rectangle | sheets | Yes | Google values; Excel range; Zoho record or cell range support to confirm. |
| `create_workbook` | Make an empty workbook | sheets_edit | No | Google create; Microsoft via a valid blank XLSX file in work storage; Zoho create to confirm. |
| `append_rows` | Append rows to a named table or range | sheets_edit | No | Google values append; Excel table row add; Zoho append semantics to confirm. |
| `write_range` | Replace values inside one rectangle | sheets_replace | No | Track target sheet and exact range. Google values update; Excel range PATCH; Zoho overwrite and blanks to confirm. |
| `export_workbook` | Export a bounded copy | sheets | Yes | Google Drive export; Microsoft file download; Zoho formats to confirm. |

## Switch groups and defaults

- Sheets and Sheet changes start on after the required grant.
- Replace cells starts off. Writes use one account and one workbook.
- Append requires a provider-supported append operation. Sheet values are
  literal by default. Formula entry needs explicit input and support.

## Data shapes returned

- Workbook has account, workbook_id, title, web_link and a bounded list of
  sheet ids and names when the provider exposes them.
- Range has sheet, range, values, row_count, column_count and `truncated`.
  Normalize blanks and simple scalar types. Treat text as untrusted.
- Write returns target range, cells or rows written and outcome.
- Export returns format, size and bounded base64 or text.

## Request budget notes

- Start with one range per call and a 1,000-cell cap. Reject oversized write
  rectangles before requesting a provider update. Cap bytes separately.
- Google offers a values batch API for later use with the same cell budget.
  One Excel range call normally suffices. Count workbook session creation
  and close if a multi-step tool ever uses a session.
- Charge metadata and download redirects for exports. Report partial reads
  with the covered range. Keep writes out of fan-out.
- Zoho batch limits and retry behavior are to confirm.

## Events

Google Drive change feeds and Graph drive delta can report workbook changes.
Read ranges again to see cell details. Neither path in this design reports
specific cell changes. Zoho Sheet notifications and WorkDrive coverage are
to confirm.

## Tests

- Fake text, formulas, blanks, numeric cells and a range beyond the cap.
- Cover precise overwrite boundaries and append failure without duplicate rows.
- Check work Excel range calls, personal account refusal and export redirects.
- Check read, edit and replace switches separately.

## Tasks

### Google

- [ ] Add workbook metadata, range read and fake fixtures.
- [ ] Add create, append and gated write with shape validation.
- [ ] Add bounded Drive export.

### Microsoft

- [ ] Add work-only workbook metadata and range reads.
- [ ] Add work create, append and gated range changes.
- [ ] Add file metadata and bounded download for personal and work drives.

### Zoho

- [ ] Confirm scopes, plan support and range addressing.
- [ ] Add metadata, read and export for confirmed formats.
- [ ] Add create, append and gated range changes where supported.

## Open questions

- Can each provider guard a range write against a concurrent edit? To confirm.
- Which export formats apply to multiple sheets and how are they named?
