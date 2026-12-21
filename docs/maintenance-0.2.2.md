# Postie 0.2.2 maintenance preview

This patch keeps the Gmail and Microsoft mail feature set from 0.2.1. It adds no new provider, OAuth scope, tool, dependency or storage migration. The wider service integrations remain in the separate 0.3 preview.

## Changes for users

- If Google and Microsoft share an email address, use the unique mailbox alias. Selecting the address alone now asks for an alias. The explicit default still works.
- `list_accounts` returns only the accounts that allow lookup. The owner still sees all linked accounts in settings. Disabling lookup does not disable other mail operations. Those have their own switches.
- Outlook search reports when more results are available from the mailbox, Junk or Deleted Items. Colliding provider message IDs no longer cause a repeat during the next multi-account mail poll.
- Gmail search requests fewer metadata fields. Full message reads and reply preparation retain their previous requests.
- The server reuses static tool descriptions, rechecks enabled tools on each discovery request and compresses the catalogue when a client accepts gzip. A search across several accounts no longer builds an entire account summary for every mailbox.
- Google and Microsoft release an unused authentication error response before the existing single refresh retry. Retry limits are unchanged.

## Checks on 17 December 2026

| Suite | Local result |
| --- | ---: |
| Worker | 244 passed |
| Installer and release checks | 113 passed |
| Account interface in headless Chrome | 48 passed |
| Total | 405 passed |

The [account tests](../test/account-maintenance.test.ts) cover individual lookup switches, duplicate addresses, repeated account scans and independent polling windows. The [provider tests](../test/mail-maintenance.test.ts) check metadata, paging and authentication cleanup. The [catalogue tests](../test/discovery-maintenance.test.ts) and [endpoint checks](../test/worker.test.ts) cover schema parity, compression, request size limits, permission changes and both JSON and event-stream clients.

The same ten synthetic accounts exposed 19 tools on both versions. For gzip-capable clients the measured catalogue body fell from 14,054 to 2,476 bytes. The decoded result stayed identical. The uncompressed response remained 14,054 bytes. Over 1,152 timed requests in the local Worker test runtime, both versions had a median of 2 ms and a 95th percentile of 3 ms. Network latency and provider response times were outside this measurement.

Before wider use, verify a real Gmail search and full thread, a paged Outlook search and client reconnection on a separate test installation. Keep Send off for these checks. A package upgrade alone does not redeploy an existing Worker.

## Publishing the stable package

The [release workflow](../.github/workflows/release.yml) runs when the owner publishes a numbered stable GitHub release from main history. It checks the package version, tag and source commit, runs the full suite, then rebuilds the archive after the GitHub environment review. A different SHA-512 stops staging. The [release tests](../cli/test/release.test.mjs) cover those source checks and rejection of prereleases, unexpected actors and mismatched tags.

For 0.2.2, review the package name, version, source, integrity and `latest` tag in npm Staged Packages before approving with two-factor authentication. Approval makes this version the default. Verify that `latest` resolves to `0.2.2` and that `alpha` still points to the separate preview. Opening a pull request does not stage or publish a package.
