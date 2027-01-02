# CI

[CI](../.github/workflows/ci.yml) runs on every pull request and on pushes to main and `codex/postie-release-*`. [Rehearse stable release](../.github/workflows/rehearse.yml) builds an unpublished candidate on release branches or on demand. [Publish npm release](../.github/workflows/release.yml) runs when the owner publishes a GitHub release. See [release instructions](release.md). [Nightly live checks](../.github/workflows/live.yml) runs on a schedule.

## The gate

The branch ruleset requires one status, `check`. That job needs every other job in CI and fails unless each one succeeded, so a failed, cancelled or skipped job blocks the merge. Add every new job to its `needs` list.

A newer push to a pull request cancels the run that is still going. A run on main is never cancelled, because [the release workflow](release.md#owner-release) requires a passing `check` job for the exact commit it publishes.

## What each job proves

Run `npm ci` once before the local commands.

| Job | What a pass means | Run it locally |
| --- | --- | --- |
| commit sign-offs | Every commit in the pull request has a `Signed-off-by` line. On a push to main it does nothing. | `git log main..HEAD` |
| types and help pages | The source and tests type check, the versions agree, and the tool reference and help page match their sources. | `npx wrangler types && npx tsc --noEmit && npm run check:version && npm run check:help` |
| worker tests and coverage | All Worker tests and connector journeys pass against fake providers, and coverage is at or above the thresholds in `vitest.config.ts`. The report is the `worker-coverage` artifact. | `npx vitest run --coverage` |
| installer tests | The command line installer passes its tests on Linux, macOS and Windows with Node 22 and 24. On Linux and macOS the release script also publishes to a registry inside the test. | `npm run test:cli` |
| interface tests | The account pages work in headless Chrome, including the accessibility checks and the local preview. The job fails if no browser is found. | `npm run test:ui` |
| install link tests | The install link Worker type checks and passes its tests. | `npm run test:link` |
| package and transport check | The npm package holds the expected files, installs cleanly, and the installed Worker answers over HTTP on loopback. | `POSTIE_FETCH_DEPENDENCIES=1 npm run test:package -- --transport` |
| self-host build and start | The bundle starts on real `workerd` with `workerd.capnp`, refuses an unsigned MCP request, serves its pages and can start a sign-in. A client then signs in over an http and an https `PUBLIC_URL`, as a TLS proxy would pass it on, and its token is accepted. | `npm run build:selfhost && node scripts/selfhost-check.mjs`, or by hand as below |
| Docker image and missing module check | The x64 image starts with fake settings on an isolated network. Its home page, MCP challenge and both metadata documents pass the installer checks. A second start with a required module missing must fail. | `node scripts/docker-smoke.mjs` on Linux with Docker |
| live runner against local fakes | The nightly runner works end to end. It does not show that a provider does. | `npm run test:live:local` |
| connect and permission matrix | Linking, unlinking and relinking accounts and every consent and switch state behave as `/api/state` says, on the real Worker with fake providers. It runs as one job for each provider, and `check` needs all three. See [live tests](live-tests.md#connect-and-permission-matrix). | `npm run test:matrix`, or `node test/live/matrix.mjs --provider <name>` |
| performance budget | Sizes, latency, cold start and stability are within budget, see below. The report is the `performance-report` artifact. | `npm run perf` |
| workflow lint and audit | `actionlint` accepts the workflows, and `npm audit` finds no high or critical advisory in runtime dependencies. | `actionlint && npm audit --omit=dev --audit-level=high` |

To start the self-host build by hand, set `OWNER_EMAILS`, `TOKEN_KEY`, `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET` and `PUBLIC_URL=http://127.0.0.1:8787` to test values, then run:

```sh
npm run build:selfhost
npx workerd serve workerd.capnp --experimental --socket-addr http=127.0.0.1:8787 --directory-path assets="$PWD/public" --directory-path state="$(mktemp -d)"
```

In a second terminal, `node cli/bin.mjs verify --url http://127.0.0.1:8787` runs the same start checks as CI.

## Matrix times

Measured on a 16-core Mac that was busy with other work, with a load average between 10 and 22 when each run started. One provider on its own took 31 s (Google), 37 s (Microsoft) and 42 s (Zoho). All three together with `npm run test:matrix` took 93 s. Before the switches proof was trimmed, one provider took up to 167 s at a load of 30, so expect times to grow with load. They have not been measured on a GitHub runner, and each job is stopped after 10 minutes.

## Performance budget

`npm run perf` builds `dist/worker.js`, starts the Worker in demo mode with fake providers on free loopback ports and measures:

- the size of the `initialize` and `tools/list` responses, plain and compressed, for the combined, smart and area connectors;
- the size of the bundle, plain and compressed;
- the median cold start of 5, from nothing to the first response;
- p50 and p95 of 200 requests each for `initialize`, `tools/list` and `list_labels`;
- at least 500 mixed requests in sequence and 200 more at 50 at a time, with no errors, and no more than the allowed drift between the first and last quarter.

The limits are in [perf-budgets.json](../scripts/perf-budgets.json) and are edited by hand. A measurement without a limit fails, and so does a limit that nothing measures, so a new or removed connector needs an edit there. When the `CI` variable is set, the time limits are multiplied by `ci_time_factor`. Raise a limit only in a pull request that says why the number grew. The full report is written to `dist/perf-report.json`.

The demo mode signs requests in by itself, so these numbers leave out the cost of checking an access token. They compare one build with another. They are not what a user sees from a deployed Worker.

## Coverage

The thresholds sit just under what was measured when they were set. When coverage rises, raise them.

## Nightly live checks

The workflow runs [the live runner](live-tests.md) against a separate test server. It never runs for a pull request.

Owner setup:

1. Create a GitHub environment named `live` and limit it to the main branch. Do this before adding any secret, as an environment without that limit can be read by a workflow on any branch.
2. Add these secrets to it: `LIVE_URL`, `LIVE_CLIENT_ID`, `LIVE_REFRESH_TOKEN`, `LIVE_ALLOWED_HOSTS` and `LIVE_ALLOWED_ADDRESSES`. Add `LIVE_DENIED_HOSTS` with the host names of real servers. `LIVE_EXPECT_VERSION` is optional. [Live tests](live-tests.md) says what each one holds and how to get the first two.
3. Start the workflow by hand once and read its summary.
4. Set the repository Actions variable `LIVE_ENABLED` to `true` to turn the nightly run on.

Without that variable the nightly run is skipped. A run started by hand does not need it. Any run that starts with one of the five required secrets missing fails and names it. `LIVE_ALLOW_SEND` is not set, so nothing is sent and those checks are reported as skipped.

A run writes the runner's table to the step summary and uploads `live-report.json`. A failed, blocked, cancelled or timed-out run opens the issue "Nightly live checks failing", or comments on it if it is already open. Close the issue once a run passes.

A test server sign-in that is revoked or expired fails the run. Sign in again with `test/live/bootstrap.mjs` and replace `LIVE_REFRESH_TOKEN`. Do not share one token between the workflow and a computer.

## Dependency updates

[Dependabot](../.github/dependabot.yml) proposes npm and action updates weekly. Versions stay exact, and every action stays pinned to a commit with its version in a comment.
