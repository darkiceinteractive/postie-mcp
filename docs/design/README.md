# Area design

An area is one unit the owner can turn on for a linked account.
Postie has nine areas: [Mail](mail.md), [Calendar](calendar.md), [Files](files.md),
[Tasks](tasks.md), [Contacts](contacts.md), [Docs](docs.md), [Sheets](sheets.md),
[Slides](slides.md) and [Chat](chat.md).

## What exists today

`PROVIDERS` maps a provider to its base scopes, scope matcher and tool dispatch.
`SERVICES` holds optional scope bundles. Mail is built in and Mail settings is
the optional service in the base code. `TOOLS` and `GROUPS` are assembled in
`src/tools.ts`. Area implementations add entries to those shared lists today.
The accounts page shows account rows with group columns, per-tool switches and
a Permissions panel. The panel already gets the optional services from `/api/state`.

## Area declaration

Extend the service registry into the area registry. Each entry imports an area
descriptor. The descriptor declares:

- A stable id, label and short description.
- Availability and the consent scopes for Google, Microsoft and Zoho. Use an
  explicit unsupported value. An empty scope list alone means no extra grant.
- Read and edit groups, plus a risky group such as Invite, Share, Send or Delete.
  Give each group an id, label, default and optional hint. An area whose only
  writes send messages can omit the ordinary edit group.
- The tool rows. Each row declares its shared name, input, group, read-only
  status, provider scope requirements and one handler per supported provider.
  Leave the handler absent for unsupported operations.
- Any extra group required by a tool, including a declared condition for calls
  such as event edits that can notify attendees.

Derive the service scope picker, `TOOLS`, `GROUPS` and state metadata from that
registry. Preserve mail's existing group keys and the `settings` consent id.
Account management stays outside the area list. Keep provider scope matching
and provider lifecycle work in their current places.

## Adding an area

After the foundation is in place, add `src/<area>-tools.ts`, one client file
per supported provider, `test/<area>.test.ts`, one fake per provider under
`test/fakes/` and `docs/design/<area>.md`. Add one descriptor import and
entry in the registry. Keep fake routes local to the area tests. Existing
provider transport helpers can be reused. Area registration needs no change
to Hub gating, link routes or page rendering.

## Consent and the account page

Select optional areas when linking, using `/<provider>/start?services=calendar,files`.
To allow an area later, use the same route with `account=` set to the existing
account key. The route requests the union of the prior grant, the base scopes
and the selected service scopes. Google also requests incremental consent.
The callback checks the linked identity before saving. A wrong account leaves
the original link alone. A relink keeps the alias and saved switches.

The page starts with the accounts list. Open an account to see its areas, then
open an area to see that account's group and tool switches. Render all levels
from `/api/state`. Add area membership, labels and availability to the state
metadata and reuse the existing account switch endpoints. Keep account-wide
health visible on the account row.

- **On** means linked, with the required grant and the area enabled.
- **Needs permission** shows which grant is missing and an **Allow** link.
  A read grant can still enable read tools while edits need permission.
- **Not available for this provider** has no consent link or active switches.
  Use the same state for known unsupported account types or missing products.
- **Off** shows an area the owner disabled. Use one stored area override in
  addition to the existing group and tool settings. Turning an area back on
  restores its previous settings, including any switches the owner left off.

Start optional areas on when linked with the required grant. Keep risky
groups off by default. Switching an area off keeps its provider grant.
The base Permissions panel already shows Allowed or Allow for a whole service.

## Hub and request limits

The Hub checks account health, provider handler availability, switches and
scope before running a tool. Today a dead grant must be linked again, while
`needs_scopes` on the account view does not by itself reject a tool with a valid
grant. Preserve that distinction. Apply the area override with group and tool
switches. Recheck the gate on each call, including each account under `all`.
Tool listing uses the same gate. Provider clients and the page never act as
the permission boundary. Evaluate conditional risky groups in the Hub before
any mutation. Where the condition depends on existing data, use the same
version for the check and the write when the provider supports it.

Start from the existing 36-request provider budget and 10-account fan-out cap.
Describe the worst case for each tool. Count refresh, preflight reads, pages,
batch operations, redirects and retries. Divide fan-out before making calls.
Skip work that cannot fit and return the account and reason. Stop paging or
reading content at the cap and return a `truncated` note. Keep any existing
continuation fields. Treat provider text as untrusted.

Use the same names and result shapes on each provider. Aim for 6 to 10 tools
per new area. Keep existing tool names and defaults for callers. Require a
named account for writes. Give anything that sends or shares its own
default-off switch. Use fakes only in tests, with synthetic records.

## Branches and merge order

```mermaid
flowchart TD
  F["feat/services-foundation"]
  A["feat/mail, feat/calendar, feat/files, feat/contacts, feat/tasks<br/>feat/docs, feat/sheets, feat/slides, feat/chat<br/>Google and Microsoft"]
  Z["feat/zoho (mail and provider setup)"]
  P["feat/zoho-&lt;area&gt; for each remaining area"]
  U["feat/accounts-page"]
  I["integration/areas"]
  E["feat/area-events"]
  F --> A
  F --> Z
  F --> U
  A --> P
  Z --> P
  A --> I
  Z --> I
  P --> I
  U --> I
  I --> E
```

The Google and Microsoft mail branch packages existing rows. Merge Google and
Microsoft areas in this order: mail, calendar, files, contacts, tasks, docs,
sheets, slides, chat. Files precedes document exports that use file transport.
Merge Zoho mail next, then the corresponding Zoho area branches in the same
order. Each waits for its matching area contract and the Zoho provider setup.
Merge the accounts page against the assembled state. Add area events last
and preserve the mail events already shipped.

Today parallel areas touch `src/tools.ts` (types, groups and rows),
`src/providers.ts` (service ids, scopes and matching), `src/hub.ts` (budget and
invite wiring), shared Google request helpers and shared fake files. Setup and
state tests also overlap when they enumerate every service. Settle the shared
transport, permission hooks and fixture wiring in the foundation. The registry
leaves one import and entry per area as deliberate shared edits. Descriptor
files and area fakes then own the contents that used to conflict.
