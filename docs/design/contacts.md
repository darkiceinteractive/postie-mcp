# Contacts

## Goal

Find saved contacts across linked accounts and open a single entry.
Create, update or remove contacts in a chosen account.

## Not in scope

- Organisation directory lookup, merging contacts or syncing address books.
- Mail, calendar and task activity lookup in the initial area.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | People API, `https://people.googleapis.com/v1` | `https://www.googleapis.com/auth/contacts.readonly`; suggestions `https://www.googleapis.com/auth/contacts.other.readonly` | `https://www.googleapis.com/auth/contacts` | Scope review tiers to confirm. Works on personal and Workspace subject to policy. Prefix search warms the cache first and returns up to 30 matches. |
| Microsoft | Outlook contacts via Graph, `https://graph.microsoft.com/v1.0` | `Contacts.Read`; suggestions `People.Read` | `Contacts.ReadWrite` | Delegated personal and work permissions; tenant policy applies. Exact email filter, with other saved-contact lookup done by bounded listing. |
| Zoho | Zoho Contacts API, `https://contacts.zoho.com` | `zohocontacts.contactapi.READ` | `zohocontacts.contactapi.CREATE`, `zohocontacts.contactapi.UPDATE`, `zohocontacts.contactapi.DELETE` | Regional host, auth form, personal and free access, public app review and rate limits to confirm. Supports contact categories; writable fields to confirm. |

Google and Microsoft contact rows and fakes exist. Suggestions are an optional
source. They require a separate grant and are excluded by default.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `search_contacts` | Search by name, email, phone or company | contacts | Yes | Google warm-up and prefix search; Graph exact email or filtered list; Zoho `q` behavior to confirm. |
| `get_contact` | Read one saved contact | contacts | Yes | Resolve the id in the chosen account. |
| `list_contact_groups` | List contact group names | contacts | Yes | Google groups, Outlook folders, Zoho categories. |
| `create_contact` | Save a contact | contacts_edit | No | Provider support differs for group and address fields. |
| `update_contact` | Change supplied fields | contacts_edit | No | Google field mask and etag; Graph PATCH; Zoho merge behavior to confirm. |
| `save_suggested_contact` | Copy an Other contact into saved contacts | contacts_edit | No | Google only. |
| `delete_contact` | Delete one contact | contacts_delete | No | Zoho method and required scope at the endpoint to confirm. |

## Switch groups and defaults

- Contacts and Contact changes are on after linking with consent.
- Delete contacts starts off.
- Search defaults to `all`. Every write names a single account.
- Suggested rows are distinct from saved contacts. Keep the provider and
  source visible when the same person appears in several accounts.

## Data shapes returned

- Contact has id, account, source, name, given_name, family_name, emails,
  phones with number and type, company, job_title, addresses, birthday,
  notes, groups, updated and writable.
- Groups contain id and name. Deletion returns account, contact_id and deleted.
- Mark notes as untrusted. Bound results, strings and arrays.
  If a provider refuses suggested contacts, saved results can still be returned.

## Request budget notes

- Google saved search takes two calls including the warm-up. Suggestions can
  add two. Graph uses at most two saved-contact pages for name search,
  and one optional people search.
- The current fan-out drops suggestions when the per-account budget is below
  five calls. Keep a note when suggestions are skipped.
- Google updates read the etag and retry one stale write. Count group lookup
  and any membership calls when planning edits. Report list truncation.

## Events

Google People has incremental sync for connections using sync tokens; no
known push path for personal contacts. Graph supports contacts delta and
contact subscriptions subject to account and resource coverage, to confirm.
Zoho Contacts change notifications and delta are to confirm.

## Tests

- Preserve the existing fake cases for mixed-account search, scope and delete
  switches, stale etag retry, field preservation and untrusted notes.
- Cover the missing suggestion grant, suggestion errors and paging limits.
- Zoho fake must cover categories, partial or full update semantics, regional
  host selection and refusals once the API contract is confirmed.

## Tasks

### Google

- [ ] Register existing People rows and isolate fake routes.
- [ ] Add bounded connections sync in the events branch.

### Microsoft

- [ ] Register existing contacts and people handlers with their distinct scopes.
- [ ] Add contacts delta in the events branch after checking resource coverage.

### Zoho

- [ ] Confirm host, auth, scope grants and update semantics with synthetic contacts.
- [ ] Add search, get and category mapping.
- [ ] Add create, update and delete with field preservation checks.

## Open questions

- Which account tiers expose the Zoho Contacts endpoints? To confirm.
- Should suggested people get a separate consent choice if the owner only
  wants the saved address book?
