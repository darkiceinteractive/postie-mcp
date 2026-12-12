# Slides

## Goal

Read slide titles and text in presentation order.
Create a deck, add a simple slide and export a bounded copy.

## Not in scope

- Shape layout, themes, transitions, image placement or speaker animations.
- Sharing and permission changes, which belong to Files.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | Google Slides API, `https://slides.googleapis.com/v1`; Drive export, `https://www.googleapis.com/drive/v3` | `https://www.googleapis.com/auth/presentations.readonly`; Drive export `https://www.googleapis.com/auth/drive.readonly` | `https://www.googleapis.com/auth/presentations` | Slides scopes are sensitive; Drive read is restricted. Public review may apply. Personal and Workspace; file access and org policy apply. |
| Microsoft | PowerPoint files via Graph drive items, `https://graph.microsoft.com/v1.0` | `Files.Read` | No edit scope for this design | Personal and work drive files; tenant consent policy applies. Metadata and export only. No Graph slide text edit in this design. |
| Zoho | Zoho Show; native API base URL to confirm. WorkDrive file API `https://www.zohoapis.com/workdrive/api/v1` | `WorkDrive.files.READ` for file metadata; native Show read scope and export grant to confirm | Native Show edit scope to confirm | Personal and work plan support, app review and native limits to confirm. WorkDrive team required for the file path. |

Publish only the operations supported by the selected account and provider.
Graph has metadata and export rows; Show text access requires confirmation.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `get_presentation` | Read title and deck details | slides | Yes | Google metadata; Graph drive item; WorkDrive metadata for Show files to confirm. |
| `read_slides` | Read slide text for a bounded interval | slides | Yes | Google slide elements; Graph unavailable; Show text read to confirm. |
| `create_presentation` | Create a blank deck | slides_edit | No | Google create; Graph unavailable; Show create to confirm. |
| `append_slide` | Add a slide with title and text | slides_edit | No | Google batch update with a simple layout; Show append to confirm. |
| `replace_slide_text` | Replace text on one selected slide | slides_replace | No | Google batch update scoped to a page id and guarded by revision; Show equivalent to confirm. |
| `export_presentation` | Download a bounded PDF or original file | slides | Yes | Drive export; Graph PDF or stored bytes; WorkDrive formats to confirm. |

## Switch groups and defaults

- Slides and Slide changes start on when linked with permission.
- Replace text starts off. Require a named account, deck and slide.
- Exports are returned directly to the caller. Sharing stays behind the
  Files Share switch.

## Data shapes returned

- Page summary has account, presentation_id, title, web_link and revision
  when supported. Return slide_count when the provider can supply it.
- Slides include id, position, title and untrusted text.
  Preserve slide order and say which interval was returned.
- Mutations return deck id, slide id when relevant and an outcome count.
- Exports include format, byte count and bounded base64. Mark cut-off reads
  with `truncated`.

## Request budget notes

- Start with at most 20 slides per response. Fetch selected pages or a
  projection where supported. Count each page fetched.
- Google can add a slide and insert text in one batch. Count the read used
  for match and revision checks before a replace.
- Count metadata, redirects and content for export. Apply the Files byte
  cap.
- No write fan-out. Show batch support is to confirm.

## Events

Drive change feeds and Graph drive delta can detect presentation file
changes. Fetch the deck again for slide details. Show-native notifications
and WorkDrive coverage for edits are to confirm.

## Tests

- Fake empty slides, nested elements, long text and a cut-off page interval.
- Cover append order, stale revision and a replacement restricted to one slide.
- Cover Microsoft export and no text-edit handler.
- Verify export byte cap and absence of writes when a switch is off.

## Tasks

### Google

- [ ] Add metadata and bounded slide text reads with a Google fake.
- [ ] Add create, append and guarded replace with an ordered batch.
- [ ] Reuse Drive export transport for bounded presentations.

### Microsoft

- [ ] Add PowerPoint metadata and bounded download or PDF conversion.
- [ ] Add fake coverage for format errors and unsupported slide edits.

### Zoho

- [ ] Confirm Show API, account tiers, scopes and WorkDrive export formats.
- [ ] Add metadata and export only for confirmed file types.
- [ ] Add native reads and edits only where the API supports the shared shape.

## Open questions

- Google presentations are native files, so `original` exports a PowerPoint
  `.pptx` copy through Drive rather than native Google file bytes.
- Microsoft Graph documents PDF conversion for PowerPoint files through
  `GET /me/drive/items/{item-id}/content?format=pdf`; the response redirects to
  a temporary download URL. Original files use the content endpoint without a
  format parameter. Graph documents a 2 MB source limit for conversion.
  See [Graph format conversion](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content-format?view=graph-rest-1.0).
- Is there a supported Show REST interface for slide text and revisions?
  To confirm.
- Should speaker notes be included in a later read option?
