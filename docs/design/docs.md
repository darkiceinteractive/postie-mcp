# Docs

## Goal

Read a document as text, create it and make small text edits.
Export a bounded copy when the provider offers the requested format.

## Not in scope

- Layout editing, comments, track changes, mail merge or bulk replacement.
- Changing document access. Use the Files Share switch for that.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | Google Docs API, `https://docs.googleapis.com/v1`. Drive export, `https://www.googleapis.com/drive/v3` | `https://www.googleapis.com/auth/documents.readonly`; Drive export of existing files `https://www.googleapis.com/auth/drive.readonly` | `https://www.googleapis.com/auth/documents` | Docs scopes are sensitive; Drive read is restricted. Public review may apply. Personal and Workspace with file access; tenant policy can restrict access. |
| Microsoft | Word files via Graph drive items, `https://graph.microsoft.com/v1.0` | `Files.Read` | No edit scope for this design | Delegated personal and work drives; tenant policy applies. Graph file metadata and export only. Word text editing through Graph has no supported contract in this design. |
| Zoho | Zoho Writer REST, `https://www.zohoapis.com/writer/api/v1` and regional equivalents to confirm | `ZohoWriter.documentEditor.READ` (to confirm per endpoint) | `ZohoWriter.documentEditor.ALL` (to confirm per endpoint) | Personal and work plan coverage, review, region routing and limits to confirm. Verify native document access separately from WorkDrive access. |

Expose Microsoft metadata and export only. Keep unconfirmed Zoho operations
absent from the registry until their capabilities and grants are established.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `get_document` | Read title, id and revision where supported | docs | Yes | Docs metadata, Graph drive item, Writer metadata to confirm. |
| `read_document` | Read bounded plain text | docs | Yes | Flatten Google paragraphs and tables in order; Writer export format to confirm. No Graph handler. |
| `create_document` | Create a blank document | docs_edit | No | Docs create; Writer create to confirm. |
| `append_document_text` | Append text to a named document | docs_edit | No | Google batch update; Writer append behavior to confirm. |
| `replace_document_text` | Replace a named text match | docs_replace | No | Require an expected match count and current revision. Google supports guarded batch updates; Writer equivalent to confirm. |
| `export_document` | Export a bounded PDF or text copy | docs | Yes | Google Drive export, Graph drive item PDF conversion, Writer formats to confirm. |

## Switch groups and defaults

- Docs read and edit start on after linking with the required grants.
- Replace text starts off. An edit uses one named account and existing
  document access. Exports return content to the caller.
- Sharing takes place through Files and requires its Share switch.

## Data shapes returned

- Metadata has account, document_id, title, optional revision and web_link.
- Text reads add text, the selected tab if applicable, and `truncated`.
  Keep text untrusted. Return a continuation only if the provider can resume.
- Mutations return document_id, revision when available and an outcome count.
- Exports add format, byte count and bounded text or base64.

## Request budget notes

- Google read normally takes one document request. Append can use one batch
  update. Guarded replacement needs a bounded read and one batch update.
- For Graph and Drive export, count metadata, conversion and any download
  redirect. Enforce the byte cap while streaming. Start with the Files
  content cap of 1,000,000 bytes.
- Count the provider operations inside a batch. Use no automatic retries for
  writes whose success is uncertain. Start with single-account calls.

## Events

Google Docs changes can be observed through Drive watch and change feeds.
Microsoft can use drive delta for Word file changes. Zoho Writer-specific
notifications are to confirm. For files held in WorkDrive, test the
WorkDrive change feed before promising document events.

## Tests

- Fake a long document, an unsupported rich element and truncation.
- Cover append of multiline text, no matching text, extra matches and a
  stale revision. No write runs after a guard fails.
- Cover export refusal, files above the byte limit and a redirect.
- Check absent Graph text handlers and both read and replace switch refusals.

## Tasks

### Google

- [ ] Add Docs metadata and bounded text extraction with a fake.
- [ ] Add create and append with guarded replace in a separate change.
- [ ] Reuse the Drive export transport with the Docs read gate.

### Microsoft

- [ ] Add Word metadata and PDF conversion through the drive client.
- [ ] Cover unsupported text operations and file download caps in the fake.

### Zoho

- [ ] Confirm Writer plans, endpoint scopes, revision and text export.
- [ ] Add metadata, read and export for confirmed formats.
- [ ] Add create and append; enable replace only if it can be guarded.

## Open questions

- Can Writer append and replace under a revision precondition? To confirm.
- Should a Google read default to the first tab or require a tab for a
  multi-tab document?
  Use the first tab by default, matching the documented Docs API behaviour;
  callers can select a tab explicitly.
- Microsoft conversion uses the documented PDF redirect. The temporary
  download URL is fetched without an authorization header.
