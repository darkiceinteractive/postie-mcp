# Test and release Postie

## Rehearse a stable version

Choose **Actions → Rehearse stable release → Run workflow**, select the branch and give a version such as `0.4.0`. A blank input uses the branch version if it is newer than npm latest, otherwise the next patch. A push to `release/**` or `codex/postie-release-*` starts the same check. A branch older than npm latest must be brought up to date first. Manual dispatch becomes available when the workflow reaches the default branch.

The runner changes only its own checkout. It runs the release checks, installs the candidate, tests transport with simulated providers, measures performance and compares a second pack against the tested SHA-512. Download the candidate artifact within 14 days for the archive, version patch, performance report and commit details. A passing rehearsal does not cover real provider consent, real delivery or npm credentials. This workflow has read-only repository access and no publishing environment.

## Prepare the release commit

1. On a clean branch off current main, run `npm ci`, then `npm run release:prepare -- 0.4.0` with the chosen stable version. You can also use `patch`, `minor` or `major`. The command updates the package, lockfile, MCP manifest, skills plugin and generated help together. It creates no commit or tag. If the desired version is already prepared, use `npm run check:version` instead.
2. Review the diff, date the changelog, commit with sign-off and open a pull request. Run the rehearsal again on the prepared commit. An empty version patch means it tested the committed version. Check CI, provider acceptance and the install link before following [Release order](#release-order).
3. Only the owner publishing a matching stable GitHub release starts the guarded npm workflow. The workflow rebuilds from the tagged commit and checks the package again. Do not publish the rehearsal archive by hand.

## Local checks

Use a clean checkout with Chrome or Chromium and no real provider configuration. Run `npm ci` once, then `npm run check:release`. The command stops on a failure, including a missing browser or stale help. It never publishes to npm, deploys a Worker or connects to a real provider account.

Run `npm run build:help` after changing the version, tool catalogue or [handbook](handbook.md). Review both [the tool reference](tools.md) and the packaged `public/help.html`. The release check compares them to their sources. Keep `help.html`, `help.css` and `help.js` together for offline use.

After the release check, run `npm run coverage`. It reports Worker statements, branches, functions and lines across `src/**/*.ts` in `coverage/index.html` and `coverage/coverage-summary.json`. The installer uses a separate Node coverage report printed in the terminal. The install-link Worker has its own report in `install-link/coverage/`. Browser tests in the release check exercise the interface separately. CI and release verification both stop on high or critical runtime advisories or a failed audit. Resolve the advisory or restore the registry connection before publishing. Check all severities with `npm audit` and `npm audit --omit=dev`. Record failed or skipped tests, and keep provider acceptance separate.

| Command | What a pass means |
| --- | --- |
| `npm run check` | Generated Worker types, type checking, Worker tests including the connector journeys, install-link tests, installer tests and browser tests including accessibility checks. This shorter command can skip browser tests when no browser is installed. |
| `npm run test:e2e` | All connector journeys pass. Each prints its numbered calls and expected refusals. |
| `npm run test:package` | The npm tarball has the expected contents and SHA-512 digest. It installs in a fresh directory, reports the correct CLI version, loads the project and bundles the installed Worker. |
| `npm run test:transport` | An isolated demo passes health and HTTP checks on loopback ports 18791 and 18792. The interactive preview on 8791 and 8792 can stay open. |
| `npm run check:release` | Full check, self-hosted build, then the package test with `--transport`. The HTTP tests start the Worker from the fresh npm installation and verify the MCP server version. |

Three more checks run in CI and before publishing, outside `check:release`:

| Command | What a pass means |
| --- | --- |
| `npm run perf` | Response and bundle sizes, latency, cold start and a short stability run are within [the budgets](../scripts/perf-budgets.json). |
| `npm run test:live:local` | The [live runner](live-tests.md) works end to end against local fake providers. It does not show that a real provider does. |
| `node scripts/docker-smoke.mjs` | The x64 Docker image serves the installer probes with isolated settings, and a missing module causes a failure. |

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
2. Limit the GitHub environment `npm` to `v*` tags. Once the tag rule of step 1 is active, give it no required reviewer, because publishing the GitHub release is the approval. To be asked once more before npm, make the owner a required reviewer. The run then waits for that click and nothing else changes. See [environment protection rules](https://docs.github.com/en/actions/reference/workflows-and-actions/deployments-and-environments).
3. Keep one npm maintainer with two-factor authentication. Limit the [trusted publisher](https://docs.npmjs.com/trusted-publishers/) to this repository, `release.yml` and environment `npm`, and allow `npm publish`. Under Publishing access, disallow tokens, which the workflow does not use. Check for other publishers or maintainers.

Whoever can create a `v*` tag can publish to npm, because GitHub runs the workflow that is in the tagged commit. Without the tag rule that includes every installed GitHub App that can write to the repository. Protect the owner's GitHub account and its tokens as well as the npm account.

Use the [version command](#prepare-the-release-commit) for each stable release. The Worker and installer use the package version. Stable releases require a reviewed commit on main.

| Intent | Package version | GitHub release | npm tag |
| --- | --- | --- | --- |
| Stable | `X.Y.Z` | `vX.Y.Z` with pre-release disabled | `latest` |

The tag must match the package version and release type. A mismatch or unsupported suffix fails before anything is published. If only the pre-release box was wrong, delete the GitHub release, keep the tag and publish the release again. Release one version at a time, because a third run replaces one that is still waiting.

The workflow has one other path, used once for `0.3.0-alpha.1`: a GitHub prerelease from the tip of `release/0.3.0-alpha.1`, approved by commit in the repository variable `POSTIE_ALPHA_1_SHA` and published under the npm tag `alpha`. It refuses any other alpha version. A new alpha needs a separate review of that rule. Never point `latest` at an alpha.

Publishing the GitHub release starts the [workflow](../.github/workflows/release.yml), which has 3 jobs and asks no one:

1. **verify** checks the actor and who started the run again, and waits up to 25 minutes for a CI run of the tagged commit whose `check` job passed. It then checks the tag, release source and package identity, and runs the full release check, the performance budget and the local live runner proof. It has no publishing credentials.
2. **publish** packs the same commit again with lifecycle scripts disabled, stops if its SHA-512 digest is not that of the tested package, and publishes it with provenance. It refuses a stable version that is not newer than npm's `latest`, so a fix to an older line cannot take `latest` back. No npm token is stored in the repository.
3. **confirm** waits up to 30 minutes until npm gives out that digest under the right tag, because npm scans a new package first. That usually takes about 5 minutes. The job then installs the package in an empty folder and runs it.

A green run means that the version is public and that npm gives out the tested package. If a job fails for a reason outside the code, such as a network fault, choose Re-run all jobs and not only the failed ones. That is safe at any point: a version that npm already has is accepted when it is the same package, and stops the run when it is not. A fault in the code needs a new commit, so follow [Rollback](#rollback) first.

A red run can still have published the version. `npm view postie-mcp@0.3.0 version` prints it when it is public. If npm refuses a version that is not public, or confirm never sees it, a staged copy from before may hold the number: find it with `npm stage list postie-mcp`, reject it with `npm stage reject <stage-id>` and choose Re-run all jobs.

Updating an individual Worker remains a separate operation.

## Release order

The Deploy button copies the default branch, and the install link serves `AI-AUTO-SETUP.md` from main. Both change at the merge. Hold the install link on the previous release until npm has the new one, so nobody gets instructions for commands their package does not have. Record the current npm latest and substitute the chosen release version for `X.Y.Z`.

1. On the release branch, set the release date in `CHANGELOG.md`, run `npm run check:release` and `npm run perf`, and finish live acceptance. The `check` status on the pull request must be green.
2. Before merging, deploy the install link from a checkout of main, pointed at the previous tag. Run this in `install-link/`:

   ```sh
   previous="$(npm view postie-mcp@latest version --prefer-online)" && test -n "$previous" &&
     npx wrangler deploy --domain <your-hostname> --var "SOURCE_URL:https://raw.githubusercontent.com/darkiceinteractive/postie-mcp/v$previous/AI-AUTO-SETUP.md"
   ```

3. Merge the pull request. The Deploy button now builds the new source. npm still serves the previous version.
4. When ready, create the tag `vX.Y.Z` on the merge commit and publish the GitHub release with pre-release disabled. This is the last approval. The workflow waits for CI on that commit.
5. Watch the run until its 3 jobs are green. Check that `npm view postie-mcp dist-tags` shows the chosen version as `latest`.
6. Point the install link back at main by running `npx wrangler deploy --domain <your-hostname>` in `install-link/`. After 5 minutes, check that `/install.md` shows the new instructions.

## Rollback

The commands and compatibility warnings below describe the historical 0.3.0 to 0.2.3 rollback. For a later release use its recorded previous version, check compatibility and rehearse that specific downgrade before advising it.

Before the publish job has started, cancel the workflow run, delete the GitHub release and its `v*` tag, and revert the merge on main with a pull request. While the tag exists, a new release with the same name builds the old commit again. Leave the install link on the previous tag until main is reverted.

Once the publish job has started, wait until the run ends and look on npm. A public version number cannot be used again.

1. Point the install link at the previous tag, as in step 2 above.
2. Move `latest` back and mark the bad version. Both need the owner's two-factor code.

   ```sh
   npm dist-tag add postie-mcp@0.2.3 latest
   npm deprecate postie-mcp@0.3.0 "Use 0.2.3 until the next release."
   ```

3. Revert the merge on main with a pull request, so that the Deploy button copies the previous code.
4. Fix forward under a new version number, such as `0.3.1`.

A server that was already upgraded stays as it is until its owner deploys again, for example with `npx postie-mcp@0.2.3 deploy --yes`, and the same `--name` if it has one. `0.2.3` has no `--areas`. [`npm run test:upgrade -- v0.2.3`](live-tests.md#upgrade-and-rollback-rehearsal) goes back to `0.2.3` on data written by `0.3.0`, with fake providers. It exits 1 with 0 failures, because it still expects a fault of `0.2.2` that `0.2.3` does not have. The 7 known faults it lists are covered by the points below. Rehearse it on the test installation before advising it, and tell owners this first:

- `0.2.3` takes a Zoho account for a Google one, so Check or Remove there sends its token to Google. Remove Zoho accounts before going back.
- `0.2.3` has no area addresses. Only connectors on `/mcp` keep working.
- Calendar webhooks get nothing more, and no notice says so.
