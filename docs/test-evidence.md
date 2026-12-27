# Release checks for 0.3.0-alpha.1

15 December 2026 · Local release review

All 3,030 automated checks passed using synthetic provider accounts. The 2,768 Worker tests, in 116 files, cover permissions, identity, message handling and other security boundaries. These are regression tests. They cannot verify real consent, token lifetime, regional service availability, delivery through a hosted server or physical devices. Use the [live acceptance plan](release.md#live-acceptance) for those checks.

## Worker coverage

| Measure | Previous local run | Current local run | Remaining |
| --- | ---: | ---: | ---: |
| Lines | 98.88% | 99.15% | 69 of 8,187 |
| Branch outcomes | 90.95% | 92.50% | 791 of 10,558 |
| Functions | 98.09% | 98.33% | 35 of 2,107 |
| Statements | 95.50% | 96.33% | 412 of 11,251 |

Both measurements include Worker TypeScript under `src/`. The denominators changed with the implementation. The account hub covered 1,376 of 1,402 lines and 1,443 of 1,577 branches. Remaining gaps include exceptional provider failures, impossible provider cases guarded by the type system, partial provider response shapes and concurrent state changes.

## Account boundaries

Each of Google, Microsoft and Zoho runs six two-mailbox scenarios against an authenticated local connector. Each case uses a distinct message, subject and mailbox identity. The two test accounts share a connector owner. Send and Read are separate permissions.

| Initial state and action | Required result |
| --- | --- |
| Read A’s known message, then search and open it as B with Send off. Read B’s own message. | The first read works, B sees only B’s data and B’s own read still works. The provider call selects B. |
| Try a reply and a forward from B using A’s identifiers. | Neither creates a draft in B. No provider lookup changes to A. |
| Enable Send on A only. Use A’s draft in B for an edit and a send. | B cannot edit A’s draft. The Send refusal occurs before any provider call. A’s draft remains editable. |
| Enable Send on both accounts, create distinct drafts, change the default to B and rename A. | The wrong mailbox and the new default cannot send A’s draft. The correct alias succeeds once in the fake. The other draft is unchanged. |
| Disable the Send group after drafting. | Sending is refused without contacting the provider. Read still works. |
| Disable the individual send action after drafting. | The same refusal holds even while the containing group is enabled. |

The fake Gmail search handler does not implement every search rule. These cases inspect mailbox selection and returned content. A suite-specific Gmail handler checks draft ownership. Provider behaviour for colliding live identifiers still needs confirmation. A draft ID is interpreted in the mailbox selected for the call.

Across every service and provider, the permission matrix keeps a second authorised account available. For each supported account operation it verifies a disabled group, an individual tool switched off, missing grants and each required grant removed independently, including alternatives that satisfy that grant. Inputs must pass schema validation. Unsupported operations are refused and no provider operation is allowed to run. Account listing, setup links and shared discovery have their own tests.

## New test suites

The 13 suites below hold 476 of the Worker cases. Each link opens the test definitions, expected responses and checks for side effects.

| Suite | Cases | What the assertions cover |
| --- | ---: | --- |
| [Account isolation](../test/mail-isolation.test.ts) | 18 | Two-mailbox checks above on all providers. |
| [Permission matrix](../test/permission-matrix.test.ts) | 27 | Group, tool, provider support and permission checks for all nine services. |
| [Consent and sessions](../test/consent-boundaries.test.ts) | 24 | Cancellation, invalid requests, session clearing, private photos, unsupported methods and transport errors. |
| [Account recovery](../test/hub-recovery.test.ts) | 33 | Wrong identity, failed re-linking, missing or damaged saved state, retained switches, account removal and photo cache controls. |
| [Notification delivery](../test/subscription-safety.test.ts) | 28 | Identity binding, expiry, renewal, consent withdrawal during signing, interrupted requests, retry IDs and gap recovery. |
| [Mail providers](../test/mail-provider-edges.test.ts) | 36 | Filters, dates, incomplete replies, attachment limits, labels, MIME and preservation of drafts. |
| [Mail confirmations](../test/mail-response-guards.test.ts) | 35 | Ambiguous outcomes, attachment retention, cleanup failures, partial batches and safe retry behaviour. |
| [Drive, OneDrive and WorkDrive](../test/file-provider-edges.test.ts) | 56 | File metadata, unknown sizes, export failures, partial sharing, invalid upload results and permissions. |
| [Calendar and tasks](../test/calendar-task-edges.test.ts) | 38 | Time conversion, recurrence, page limits, missing calendars, failed reads and unconfirmed changes. |
| [Contacts](../test/contact-provider-edges.test.ts) | 33 | Partial results, suggested entries, ambiguous matches, safe updates and field preservation. |
| [Tasks and chat](../test/task-chat-edges.test.ts) | 27 | Message and thread scope, missing grants, date filters, truncation and request limits. |
| [Documents, workbooks and presentations](../test/office-provider-edges.test.ts) | 98 | Document revisions, worksheet values, missing metadata, file transfers, ZIP and XML handling. |
| [Writer and Show](../test/zoho-office-validation.test.ts) | 23 | Mismatched documents, unexpected downloads, incomplete shapes, invalid slides and ambiguous creation. |

## Other checks and reproduction

The installer has 144 cases, the install link has 13, and the interface, preview and accessibility checks have 105. The latter include 12 automated accessibility scans. The packaged local Worker also passed 21 health checks and 186 HTTP scenarios of 48 measured requests each. These HTTP checks use simulated Google and Microsoft accounts. Zoho has separate connector tests.

Start with the [release instructions](release.md). In an isolated checkout with dependencies installed and Worker types generated, use the commands below. The verbose output lists the individual cases. Open the generated coverage report to inspect the specific missed lines and branches.

```sh
npx tsc --noEmit
npx vitest run --coverage --reporter=verbose
npx vitest run test/mail-isolation.test.ts test/permission-matrix.test.ts test/subscription-safety.test.ts --reporter=verbose
npm run check:release
```

See [mail and calendar recovery](events.md) before upgrading. A named subscription created before identity binding carries on if its name still means the account it was reading. Otherwise it ends and must be recreated. The tested installer prevents a prerelease from deploying or setting secrets on the default stable Worker name. Always use a separate test target, even when your stable Worker has a custom name.
