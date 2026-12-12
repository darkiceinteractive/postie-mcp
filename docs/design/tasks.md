# Tasks

## Goal

Read task lists and find open or completed work across accounts.
Create, change, complete or reopen tasks in a chosen list.

## Not in scope

- Moving tasks between lists or syncing tasks across providers.
- Editing recurrence rules, editing checklist items or managing shared plans.

## Providers

| Provider | Product, API and base URL | Read scopes | Edit scopes | Review, accounts and limits |
| --- | --- | --- | --- | --- |
| Google | Google Tasks API, `https://tasks.googleapis.com/tasks/v1` | `https://www.googleapis.com/auth/tasks.readonly` | `https://www.googleapis.com/auth/tasks` | Review tiers to confirm. Personal and Workspace subject to policy. Due dates are date-only in the API. |
| Microsoft | Microsoft To Do via Graph, `https://graph.microsoft.com/v1.0` | `Tasks.Read` | `Tasks.ReadWrite` | Delegated personal and work support; tenant policy applies. Dates and times include time zones. No cross-list move exposed. |
| Zoho | Zoho Mail Tasks REST, `https://mail.zoho.com/api` and regional equivalents; task route details to confirm | `ZohoMail.tasks.READ` (to confirm) | `ZohoMail.tasks.ALL`; narrow delete scope to confirm | One personal list plus group projects. Create worked on an organisation plan; id mapping, personal and free access, rate limits and app review to confirm. |

Google and Microsoft handlers and fakes exist. Keep the current task tool names.

## Tools

| Name | Does | Group | Read-only | Provider notes |
| --- | --- | --- | --- | --- |
| `list_task_lists` | List account task lists | tasks | Yes | Google lists, To Do lists, Zoho personal list and projects. |
| `list_tasks` | List tasks with status, date or text filters | tasks | Yes | Google includes hidden completed tasks on done queries. Text filtering is local. |
| `get_task` | Read a task | tasks | Yes | Use the list and task id; Zoho id mapping to confirm. |
| `create_task` | Add a task with optional details | tasks_edit | No | Google can set a parent. To Do can link to a source message. Zoho creation worked; optional fields to confirm. |
| `update_task` | Change supplied fields | tasks_edit | No | Google drops supplied due time with a note. To Do retains it. Zoho documents one PUT per field. |
| `complete_task` | Complete or reopen | tasks_edit | No | Map open and done to provider status values. |
| `create_task_list` | Add a list | tasks_edit | No | Google and To Do. Zoho personal list does not support this. |
| `rename_task_list` | Rename a list | tasks_edit | No | Google and To Do. Zoho personal list does not support this. |
| `delete_task` | Remove a task | tasks_delete | No | Zoho delete method and grant to confirm. |
| `delete_task_list` | Remove a non-default list | tasks_delete | No | Keep default-list refusal. No Zoho personal handler. |

## Switch groups and defaults

- Tasks and Task changes start on after consent.
- Delete tasks starts off and covers both task and list deletion.
- List calls can fan out under `all`. A write names one account.

## Data shapes returned

- Task has id, account, list_id, list_name, title, notes, status, due,
  due_time, reminder, importance, parent_id, recurrence, link and updated.
- List has id, name and default. Delete returns account, list_id and
  deleted, plus task_id for a task deletion.
- Notes are untrusted. Due is a date; return optional fields only where
  supported, or null. Return a note when a requested due time is dropped.

## Request budget notes

- Google caps listing at five pages, then lowers task pages for fan-out.
  Count list discovery and task reads. Graph uses bounded lists and follows
  task page links within the limit. Preserve the existing `more` flag.
- A known-list lookup can avoid discovery. Count linked resource access
  and any provider mutation read. Use local text filters over bounded pages.
- Zoho may require one write per field. Bound writes up front and return
  which fields were saved if a later write fails. Batch support to confirm.

## Events

Google Tasks has an updated-since filter, with polling needed for changes.
Microsoft Graph has To Do task delta. Push support and resource coverage are
to confirm. Zoho Tasks notifications and delta are to confirm. Cursor work
belongs in the events branch.

## Tests

- Preserve mixed-account fan-out, status filters and notes wrapping.
- Cover Google time loss, Graph time zones and source links, reopen and
  default-list deletion refusal.
- Zoho fake must cover a create response with multiple ids, field-specific
  PUT, missing delete permission and partial updates.

## Tasks

### Google

- [ ] Register the current Tasks adapter and isolate its fake routes.
- [ ] Add updated-since polling with deletion handling in the events branch.

### Microsoft

- [ ] Register current To Do rows with the existing grant mapping.
- [ ] Add To Do delta cursors in the events branch.

### Zoho

- [ ] Confirm the task id, read and delete grants, and update response shapes.
- [ ] Map personal and group lists and add bounded read and create.
- [ ] Add status and field changes with partial results, then gated deletion.

## Open questions

- Does Zoho support multiple field changes per request? To confirm.
- Should Zoho project features appear later as a separate group?
- Which provider change feeds preserve deletion after a cursor expires?
