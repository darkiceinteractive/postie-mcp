# Test and release Postie

## Local checks

Use a clean checkout with Chrome or Chromium and no real provider configuration. Run `npm ci` once, then `npm run check:release`. The command stops on a failure, including a missing browser or stale help. It never stages a package, publishes to npm, deploys a Worker or connects to a real provider account.

Run `npm run build:help` after changing the version, tool catalogue or [handbook](handbook.md). Review both [the tool reference](tools.md) and the packaged `public/help.html`. The release check compares them to their sources. Keep `help.html`, `help.css` and `help.js` together for offline use.

After the release check, run `npm run coverage`. It reports Worker statements, branches, functions and lines across `src/**/*.ts` in `coverage/index.html` and `coverage/coverage-summary.json`. The installer uses a separate Node coverage report printed in the terminal. The install-link Worker has its own report in `install-link/coverage/`. Browser tests in the release check exercise the interface separately. CI and release verification both stop on high or critical runtime advisories or a failed audit. Resolve the advisory or restore the registry connection before staging. Check all severities with `npm audit` and `npm audit --omit=dev`. Record failed or skipped tests, and keep provider acceptance separate.

| Command | What a pass means |
| --- | --- |
| `npm run check` | Generated Worker types, type checking, Worker tests including the connector journeys, install-link tests, installer tests and browser tests including accessibility checks. This shorter command can skip browser tests when no browser is installed. |
| `npm run test:e2e` | All connector journeys pass. Each prints its numbered calls and expected refusals. |
| `npm run test:package` | The npm tarball has the expected contents and SHA-512 digest. It installs in a fresh directory, reports the correct CLI version, loads the project and bundles the installed Worker. |
| `npm run test:transport` | An isolated demo passes health and HTTP checks on loopback ports 18791 and 18792. The interactive preview on 8791 and 8792 can stay open. |
| `npm run check:release` | Full check, self-hosted build, then the package test with `--transport`. The HTTP tests start the Worker from the fresh npm installation and verify the MCP server version. |

Two more checks run in CI and before staging, outside `check:release`:

| Command | What a pass means |
| --- | --- |
| `npm run perf` | Response and bundle sizes, latency, cold start and a short stability run are within [the budgets](../scripts/perf-budgets.json). |
| `npm run test:live:local` | The [live runner](live-tests.md) works end to end against local fake providers. It does not show that a real provider does. |

CI runs these as separate jobs, described in [CI](ci.md).

The package installation uses the local npm cache by default. On an empty cache, allow public dependency downloads with `POSTIE_FETCH_DEPENDENCIES=1 npm run check:release`. This is how CI runs the checks. The provider fixtures remain local. Set `CHROME_PATH` if the browser is installed outside the usual locations.

## Connector acceptance

**Given** a fresh installation, an owner and a synthetic account, **when** the owner links a provider and adds an area connector, **then** the following checks must pass.

1. Request the area's permissions and complete the provider callback. Refuse an unauthenticated MCP request, register the client, approve access with PKCE and initialise MCP. Verify the server version.
2. Check the advertised tools and call every supported one in sequence. Check result fields and read back changes where supported. Fake providers handle all mail, drafts, sends, edits and deletes.
3. Disable a provider read and account lookup. Confirm both fail with the same access token. Restart the Durable Object, confirm both remain disabled, restore them and compare the responses.
4. Refresh the MCP token. Repeat a provider read, discovery and account lookup without relinking.

The expected number of successful tools includes account lookup on each supported connection. Each row counts registered tools under the full set of grants. Some operations have narrower inputs or outputs on individual providers. See [provider coverage](provider-coverage.md).

| Provider | Mail | Calendar | Files | Contacts | Tasks | Docs | Sheets | Slides | Chat |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Google | 23 | 9 | 11 | 8 | 11 | 7 | 7 | 7 | 7 |
| Microsoft | 22 | 9 | 11 | 8 | 11 | 7 | 7 | 7 | 7 |
| Zoho | 21 | 9 | 11 | 7 | 8 | 5 | 7 | 5 | 7 |

When adding support, extend the matching provider fixture, add a journey in [test/e2e](../test/e2e) using the shared helper, and update the matrix test and this table. Include a repeatable read. The helper compares the names of successful calls with the provider registry. A discovery test compares the full schemas and annotations with the SDK.

For the six directions between Google, Microsoft and Zoho, run `npx vitest run test/transfer-docs.test.ts test/transfer-sheets.test.ts test/transfer-calendar.test.ts test/events-route.test.ts test/calendar-events.test.ts`. The transfer fixtures parse tool inputs and exercise registered handlers against in-memory providers. They verify text copies, safe worksheet values and guest-free event copies with approved title changes. Check independent destination reads, unchanged sources, conflict handling and duplicate prevention. The separate MCP journeys cover permissions, connector isolation and event polling. These tests never use live accounts.

The stability scenario checks concurrent calls, isolation, a provider outage, a partial result and recovery. Streaming tests delay a read until an early progress event arrives, verify a single final result and exercise an ordinary read and a JSON client. The HTTP run covers two combined and nine area addresses with Google and Microsoft fixtures. Compare the first and last response byte timings, wire bytes and decoded bytes across repeat runs on the same machine. Timings are diagnostic. An incorrect response, lost connection, encoding mismatch or unexpected reconnect fails the run.

A local pass cannot establish third-party consent, token lifetime, service quotas, regional behaviour or buffering by a deployed proxy. Use separate synthetic tenants for any later provider acceptance. Keep real credentials and provider data out of the suite.

## Live acceptance

Start with the local package in a separate test installation. For the installed Worker check, run `npm run test:package -- --transport`. It installs the tarball, starts a loopback Worker with synthetic providers and removes the temporary installation afterwards. No registry release is required.

Before proposing a stable release, use an isolated Worker and dedicated accounts with synthetic data. Record the tested version, provider, region, client, result and time for each step. Keep credentials, message content and real account identifiers out of the report.

1. Install the release candidate on the test Worker. Connect a real MCP client, link each supported provider through its consent screen, check requested permissions and compare discovery with the table above.
2. For each area, read known items and verify content against the native service. For mail, check an attachment, new-mail deduplication and a draft reopened after editing. Keep Send off. Exercise changes only on disposable items within the agreed test scope.
3. Disable a tool for one account, confirm it is refused without reconnecting and verify a second account still works. Restore the switch and repeat. Check revoked and restored access with a test account.
4. Reconnect the client and restart the test host. Repeat reads after real provider token expiry and the next day. Check that scopes, account selection and switches persist.
5. Check a slow read through the deployed proxy for an early progress event and one final result. Check finite discovery with and without gzip. Record failures, partial results and any need to relink.
6. Run `npm run test:upgrade`, then rehearse an upgrade from the prior stable version on the test installation. Verify the same linked accounts and permissions afterwards. Do not release the candidate until the checks pass and the owner approves it.

## Owner release

Set up the following controls before the first release with this workflow.

1. Protect the main branch, review changes to the workflows and restrict creation, movement and deletion of `v*` tags to the owner. Set the repository Actions variable `POSTIE_RELEASE_OWNER_ID` to the owner's numeric GitHub user ID.
2. Limit the GitHub environment `npm` to `v*` tags. Set the owner as the only required reviewer. Allow the owner to review their own release and disable administrator bypass. See [environment protection rules](https://docs.github.com/en/actions/reference/workflows-and-actions/deployments-and-environments).
3. Keep one npm maintainer with two-factor authentication. Limit the [trusted publisher](https://docs.npmjs.com/trusted-publishers/) to this repository, `release.yml` and environment `npm`. Allow staging alone. Disable direct publication, dist-tag changes and token publishing, and check for other publishers or maintainers.

For each release, update the package and lockfile together. The Worker and installer use the package version. Review any corresponding plugin changes and run the full checks. Stable releases require a reviewed commit on main.

| Intent | Package version | GitHub release | npm after approval |
| --- | --- | --- | --- |
| Stable | `0.3.0` | `v0.3.0` with pre-release disabled | `latest` |

The tag must match the package version and release type. A mismatch or unsupported suffix fails before staging.

The workflow has one other path, used once for `0.3.0-alpha.1`: a GitHub prerelease from the tip of `release/0.3.0-alpha.1`, approved by commit in the repository variable `POSTIE_ALPHA_1_SHA` and staged under the npm tag `alpha`. It refuses any other alpha version. A new alpha needs a separate review of that rule. Never point `latest` at an alpha.

The [workflow](../.github/workflows/release.yml) checks the actor and re-run initiator, then requires a CI run of the tagged commit whose `check` job passed. It then checks the tag, release source and package identity. The validation job also runs the performance budget and the local live runner proof, and staging cannot start unless all of it passed. The validation job has no publishing credentials. Review its result and approve the protected environment. A separate job repacks the same commit with lifecycle scripts disabled and compares its SHA-512 digest with the tested package before staging. No npm token is stored in the repository.

Review the staged package, version, source and integrity on npm. Only [approving the stage with two-factor authentication](https://docs.npmjs.com/staged-publishing/) makes this version public on npm. Reject a mismatch. Before retrying a failed job check for an existing stage or published version. After approval, verify the registry version and compare its integrity with the tested digest. Updating an individual Worker remains a separate operation.

## Release order

The Deploy button copies the default branch, and the install link serves `AI-AUTO-SETUP.md` from main. Both change at the merge. npm changes later, because a stable release must be a commit that is already on main. Hold the install link on the previous release until npm has the new one, so that nobody following it gets instructions for commands their package does not have. The examples go from `0.2.2` to `0.3.0`.

1. On the release branch, set the release date in `CHANGELOG.md`, run `npm run check:release` and `npm run perf`, and finish live acceptance. The `check` status on the pull request must be green.
2. Before merging, deploy the install link from a checkout of main, pointed at the previous tag. Run this in `install-link/`:

   ```sh
   npx wrangler deploy --domain <your-hostname> --var SOURCE_URL:https://raw.githubusercontent.com/darkiceinteractive/postie-mcp/v0.2.2/AI-AUTO-SETUP.md
   ```

3. Merge the pull request. The Deploy button now builds `0.3.0` from source, with the guides that match it. `npx postie-mcp` is still `0.2.2` until step 6, so finish the next steps in one sitting.
4. Wait for CI on the merge commit to pass, as the release workflow refuses a commit without a passing `check` job. Then create the tag `v0.3.0` on that commit and publish the GitHub release with pre-release disabled.
5. Review the validation job, then approve the `npm` environment.
6. Approve the staged package on npm. Check that `npm view postie-mcp dist-tags` shows `0.3.0` as `latest`, that the integrity matches the tested digest and that `npx postie-mcp@0.3.0 --version` answers.
7. Point the install link back at main by running `npx wrangler deploy --domain <your-hostname>` in `install-link/`. After 5 minutes, check that `/install.md` shows the new instructions.

## Rollback

Before npm approval, reject the staged package on npm, delete the GitHub release, and revert the merge on main with a pull request. Leave the install link on the previous tag until main is reverted.

After npm approval a version number cannot be used again.

1. Point the install link at the previous tag, as in step 2 above.
2. Move `latest` back and mark the bad version. Both need the owner's two-factor code.

   ```sh
   npm dist-tag add postie-mcp@0.2.2 latest
   npm deprecate postie-mcp@0.3.0 "Use 0.2.2 until the next release."
   ```

3. Revert the merge on main with a pull request, so that the Deploy button copies the previous code.
4. Fix forward under a new version number, such as `0.3.1`.

A server that was already upgraded stays as it is until its owner deploys again, for example with `npx postie-mcp@0.2.2 deploy` and the same areas. [`npm run test:upgrade`](live-tests.md#upgrade-and-rollback-rehearsal) goes back to `0.2.2` on data written by `0.3.0`, with fake providers. Rehearse it on the test installation before advising it, and tell owners this first:

- `0.2.2` takes a Zoho account for a Google one, so Check or Remove there sends its token to Google. Remove Zoho accounts before going back.
- `0.2.2` has no area addresses. Only connectors on `/mcp` keep working.
- Calendar webhooks get nothing more, and no notice says so. On a server set up in the browser, mail webhooks end.
- `0.2.2` does not keep variables set in the Cloudflare dashboard when it is deployed. Note them down first.
