# Calendar

## Goal

Read calendars and events, and look for free time.
Create and change events. Invite or reply only when the account allows it.

## Not in scope

- Editing recurrence rules or managing calendar access.
- Booking rooms or changing calendars on behalf of another account.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | Google Calendar API, `https://www.googleapis.com/calendar/v3` | `https://www.googleapis.com/auth/calendar.readonly` | `https://www.googleapis.com/auth/calendar.events` | Sensitive scopes; public app verification applies. Personal and Workspace, subject to calendar access and org policy. |
| Microsoft | Outlook Calendar via Graph, `https://graph.microsoft.com/v1.0` | `Calendars.Read` | `Calendars.ReadWrite` | Delegated scopes support personal and work. No inherent admin consent requirement; tenant policy applies. Calendar views need a date range. |
| Zoho | Zoho Calendar REST, `https://calendar.zoho.com/api/v1` with regional equivalents to confirm | `ZohoCalendar.calendar.READ`, `ZohoCalendar.event.READ`, `ZohoCalendar.freebusy.READ` | `ZohoCalendar.event.CREATE`, `ZohoCalendar.event.UPDATE`, `ZohoCalendar.event.DELETE` | Organisation trial operations verified. Personal and free access and public app review to confirm. List windows up to 31 days. Update needs an etag and full event data. |

Google and Microsoft handlers exist. The rows below retain their names.
The Google link asks for both scopes, since edit concerns events only.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `list_calendars` | List calendars and access | calendar | Yes | Google calendar list; Graph calendar collection; Zoho calendar list. |
| `list_events` | List occurrences in a window | calendar | Yes | Google event listing; Graph calendar view with local text filtering; split Zoho windows as budget allows. |
| `get_event` | Read one event | calendar | Yes | Uses the selected calendar and event id. |
| `find_free_time` | Return open time blocks | calendar | Yes | Google free/busy; Graph reads calendar views; Zoho free/busy verified. |
| `create_event` | Add an event | calendar_edit, invite when needed | No | Check supplied guests before writing. Zoho passes event data in a query parameter. |
| `update_event` | Change supplied fields | calendar_edit, invite when needed | No | Check existing guests as well as new ones. Zoho reads and merges before full replace. |
| `delete_event` | Delete an event | calendar_edit, invite when needed | No | Existing guests may receive a cancellation. |
| `respond_event` | Accept, tentatively accept or decline | invite | No | Google and Graph have handlers. Zoho support to confirm. |

## Switch groups and defaults

- Calendar and Calendar changes start on after consent.
- Invites starts off. The current Hub checks for other attendees before event
  changes and uses Invites for RSVP. Keep that behavior when moving to a
  declarative extra gate, including when an edit clears the attendee list.
- Changes use one account. Calendar and event lists can use `all`.

## Data shapes returned

- Calendar has id, name, primary, can_edit and timezone.
- Event has id, calendar, title, start, end, timezone, all_day, location,
  description, attendees with responses, organiser, recurrence and link.
- Return the account on results. Use ISO 8601 offsets on timed events and
  an exclusive end date for all-day events. Wrap descriptions as untrusted.
- Free time returns start and end pairs. Changes return an event or its id
  and a deletion or response status.

## Request budget notes

- Account-wide lists budget pages first, then calendars. Existing limits
  include at most 25 calendars per event scan. Report skipped work in
  `truncated`.
- Google free/busy can check several calendar ids in one request.
  Graph calendar views page per calendar. Include the attendee pre-read in
  a write's budget. Zoho updates add the etag read and may need a re-read.
- Get, create and RSVP each start with one provider operation. Update and
  delete can add reads for the attendee check and existing event data.
- Charge every Zoho 31-day window against the same cap.

## Events

Google supports event watch channels and incremental sync tokens. Graph
supports event subscriptions and calendar view delta for a chosen window.
Zoho Calendar has no known change feed. A bounded window recheck needs a
rule for detecting deleted events. Area event wiring comes after integration.

## Tests

- Keep fake coverage for time zones, all-day dates, paging and fan-out.
- Cover guests added, retained or cleared, plus cancelled meetings and RSVP
  refusal with Invites off.
- Zoho fake needs the date cap, etag conflicts, full replacement, free/busy
  parsing and the absent RSVP handler.

## Tasks

### Google

- [ ] Move the existing calendar descriptor and fake routes into the area structure.
- [ ] Add event watch and sync token handling in the events branch.

### Microsoft

- [ ] Register existing calendar view and event handlers under the area descriptor.
- [ ] Add event subscriptions and delta handling in the events branch.

### Zoho

- [ ] Add list, get and free/busy using the regional API and bounded windows.
- [ ] Add create, full update with etag and delete with notification gating.
- [ ] Decide RSVP availability after confirming the provider behavior.

## Open questions

- Zoho RSVP, attendee notifications and regional host coverage are to confirm.
- What should a polling client receive when an event moves outside its window?
