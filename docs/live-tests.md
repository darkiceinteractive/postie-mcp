# Live tests

The live runner is an MCP client that checks a deployed test server from the outside, with real providers and disposable accounts. It creates items, reads them back, changes them, removes them and copies between providers. It is meant to run every night without anyone watching.

Results describe the disposable accounts of one test server on one night. They say nothing about other accounts, tenants, regions or plans. Never link a mailbox that anyone uses to this server.

## Prepare the test server

1. Deploy a separate Worker for testing. Do not reuse a server that holds real accounts.
2. Create disposable accounts, at least one for each provider to be tested, and link them on the accounts page. Allow every area you want tested. An area that is not allowed is reported as blocked.
3. Choose the switches for each account. Two are off when an account is linked and stop a case from cleaning up after itself, so without them the case is skipped: **Delete contacts** and **Delete tasks**. **Delete tasks** covers task lists too: without it no list is created or renamed. Zoho also needs **Invites** before it lets a tool change or delete an event.
4. Leave some other switches off. The runner then checks that each tool behind them is refused. Two accounts of one provider with different switches cover both sides.

## Sign the runner in once

This is the only step for a person. Run it on a computer with a browser:

```sh
export LIVE_URL=https://postie-test.example.com
export LIVE_ALLOWED_HOSTS=postie-test.example.com
node test/live/bootstrap.mjs --out "$HOME/.config/postie-live/token.json"
```

The folder must exist. Open the address it prints, choose Allow and sign in as the owner of the test server. The client id and refresh token are saved to the file, which only your user can read. No token is printed. Use `--force` to replace the file. After a year without a run the sign-in expires and this step is needed again.

## Run it

```sh
export LIVE_TOKEN_FILE="$HOME/.config/postie-live/token.json"
export LIVE_ALLOWED_ADDRESSES=first-test-account@example.com,second-test-account@example.net
node test/live/run.mjs --report /tmp/postie-live.json
```

| Name | Meaning |
| --- | --- |
| `LIVE_URL` | Required. Address of the test server, with or without `/mcp`. |
| `LIVE_ALLOWED_HOSTS` | Required. Exact host names the runner may contact, separated by commas, with the port if it is not the usual one. No wildcards. |
| `LIVE_DENIED_HOSTS` | Parts of host names that must never be contacted, separated by commas, for example `mail-everyday`. They are refused even if also listed as allowed. |
| `LIVE_ALLOWED_ADDRESSES` | Required. Addresses of the linked test accounts. Any other linked account is left alone. |
| `LIVE_TOKEN_FILE` | File from the sign-in step. Each run saves the newest refresh token there, and the file wins over the two values below. |
| `LIVE_CLIENT_ID`, `LIVE_REFRESH_TOKEN` | The same two values, for a place that cannot keep a file. |
| `LIVE_EXPECT_VERSION` | Fail at once if the server reports another version. |
| `LIVE_ALLOW_SEND` | `1` lets the runner reach other people: one mail message from each account to the next listed test account (the only mail on which `archive`, and `star` on Microsoft, can be checked), the chat message below, which everyone in that space can read, and the check that an invitation to a listed test account is refused while **Invites** is off. Removing a leftover event also notifies any guests it has, even ones not on the list. With any other value no mail, chat message or invitation is sent, an event with guests is not deleted, and no provider is asked to notify anyone. The checks that would send are reported as skipped. A file may still be shared, without a notification, with a test account. |
| `LIVE_CHAT_SPACE` | One chat space id, as `list_chat_spaces` gives it. With `LIVE_ALLOW_SEND=1`, one test account posts one message there each run. A tool cannot delete it, so make a space for this and give it a name that starts with `postie-live` (any letter case). The runner posts only when `list_chat_spaces` shows that name for the id. It does not check who is in the space, so add only test accounts. The account that has this space also reads it. Other accounts read the first space listed for them. |
| `LIVE_DELAY_MS` | Pause between calls. Default 300. |
| `LIVE_ZOHO_DELAY_MS` | The same for Zoho accounts, which allow about 30 requests a minute. Default 4000. |
| `LIVE_POLL_MS` | Pause before a read is repeated because a new item is not visible yet. Default 5000. |

## Outcomes

The summary is printed. It and `manual_cleanup` in the report list what you may have to remove yourself, by kind, account number and the runner's own name for the item:

- what a switched-off tool made or may have made where no tool can remove it: a label, a filter, a chat message, a file share or a task list;
- an item the runner tried to remove but could not confirm as removed;
- a leftover event with guests, which is not deleted unless `LIVE_ALLOW_SEND` is `1`.

The list is not a full inventory. The chat message posted on purpose is not on it, and neither is anything from a change whose answer was lost outside those switch checks, or from a killed run. A later run removes such mail, events, files, folders, contacts, tasks and task lists when its search finds them. A task list is found only where **Delete tasks** is on.

The report holds the tool, provider, area, outcome, duration and an error class for each check. It never holds message text, subjects, addresses, ids or tokens. Accounts appear as a number, in the order `list_accounts` gives them.

| Outcome | Meaning |
| --- | --- |
| `pass` | The tool did its job and, where it made or changed something, a separate read confirmed it. |
| `fail` | Wrong answer, an error, or a switch that did not hold. `gate_open` means a tool ran although its switch is off. `side_effect` means a refused call still changed something. |
| `refused` | The tool's switch is off and the server refused it, as it should. |
| `unsupported` | The provider, plan or region does not offer it. |
| `blocked` | A person has to act. `needs_relink`: link the account again. `needs_permission`: allow the area on the accounts page. `no_test_accounts`: no linked account is on the list. |
| `skipped` | Not tried, with the reason. `no_cleanup`: the switch that would remove the item is off. `send_not_allowed`: `LIVE_ALLOW_SEND` is not `1`. `not_reached`: an earlier step of the case did not succeed. `needs_sent_message`: no listed account may send, so there is no delivered message to check on. `no_read_check`: no read would show whether the change happened. `no_chat_space`, `no_chat_message`: there is nothing to read. `chat_space_not_test`: the space's name does not start with `postie-live`. `chat_space_unverified`: the account's list of spaces did not show the id. |

Copies appear as `copy_event`, `copy_document_text` and `copy_sheet_values`, with the direction as the provider, for example `google>zoho`. They go one way and check that the source did not change. `list_accounts` and `postie_status` are recorded once, with `server` as the provider, when the runner's opening calls to them are answered. `tools_not_exercised` in the report lists the tools that no check called, so a clean run is not mistaken for full coverage.

| Exit code | Meaning |
| --- | --- |
| 0 | Nothing failed and nothing is blocked. Skipped checks do not change this, so read the summary. |
| 1 | At least one failure, or the server could not be reached. |
| 2 | No failures, but something is blocked. |
| 3 | Refused to start. The settings are missing or unsafe, and nothing was sent. |

## Tools without a live check

A run lists the tools no check called in `tools_not_exercised`. With every switch on, the tools in this table are never called, and neither is `append_rows` (see below). Where one of them is switched off, the runner still checks that it is refused.

| Tool | Why there is no live check |
| --- | --- |
| `add_account` | It only hands out the address of the accounts page, for a person to follow. |
| `create_label` | No tool removes a label, so every run would leave one behind. |
| `create_filter` | No tool removes a filter or inbox rule. |
| `list_filters`, `list_send_as` | No case yet. |
| `get_attachment` | No tool can make a message with an attachment, and only the run's own mail is read. |
| `reply_draft` | A draft cannot be replied to, and the runner makes no reply to a delivered message: who it would be addressed to does not show in the arguments. |
| `forward_draft` | The runner never forwards mail. A forwarded subject also does not start with the run's prefix, so a later run could not find a leftover. |
| `reply_chat_message` | It would post another chat message that no tool can delete. |
| `respond_event` | It answers another person's invitation, which the organiser is told about. |
| `save_suggested_contact` | A suggestion cannot be made on demand, so the run would be saving somebody it did not create. |
| `replace_document_text`, `replace_slide_text` | No case yet. |

Some tools are checked only in part:

- `append_rows` is used to fill a new workbook only where `write_range` is off.
- `archive` is checked on Google and Microsoft, and only with `LIVE_ALLOW_SEND=1`. A draft is not in the inbox, and Zoho keeps archived mail in its folder.
- `star` is not tried on a Microsoft draft, which Outlook refuses. There it needs `LIVE_ALLOW_SEND=1`.

## Safety rules

The code enforces these for every call, whatever a case asks for.

- It contacts only a host named in `LIVE_ALLOWED_HOSTS`, over https unless it is loopback. It never follows a redirect, and stops if the server names a different host for itself. A host that is not on the list is always refused, and so is one matching `LIVE_DENIED_HOSTS`. Put your everyday server there.
- Every item it creates starts with `postie-live-` and the run's own id. It changes or deletes only items it made in this run, or leftovers with that exact pattern.
- Each run first removes leftovers of runs that started at least two hours earlier, so it does not disturb a run that is still going. What a killed run left is removed by the first run two or more hours later. Items of younger runs, and names that only look similar, are left alone. Files are moved to the trash, not deleted for good.
- Recipients, guests and people to share with that the runner names must be in `LIVE_ALLOWED_ADDRESSES`, or the call is not made.
- A chat message is posted only to `LIVE_CHAT_SPACE`, and only after its name is found to start with `postie-live`. Its members are not checked.
- A draft is sent only after everyone on it is found on the address list. Reply and forward drafts are never made from real mail.
- The mail organise tools act only on a draft this run made, or on the test message it sent.
- `find_person` is asked only for the test account's own address.
- A tool that can change something and is not known to the runner is never called.
- Calls run one at a time with a pause. `Retry-After` is honoured. A change with an unclear answer is not repeated.
- Test items are removed after each case, also after a failure, Ctrl+C or a stop signal. A killed process cannot do that, and a later run removes what it left.

Checks of switched-off tools use ids that belong to nothing. Where the account may still be read, the runner also looks for anything the call might have made.

## Every night with launchd

Put the settings in a file only you can read, for example `~/.config/postie-live/env`, one `NAME=value` per line. Save this as `~/Library/LaunchAgents/com.example.postie-live.plist`, replace the paths, and load it with `launchctl bootstrap gui/$(id -u) <path to the file>`.

```xml
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>com.example.postie-live</string>
  <key>WorkingDirectory</key><string>/path/to/postie</string>
  <key>ProgramArguments</key>
  <array>
    <string>/bin/sh</string>
    <string>-c</string>
    <string>set -a; . "$HOME/.config/postie-live/env"; exec /path/to/node test/live/run.mjs --report "$HOME/.config/postie-live/report.json"</string>
  </array>
  <key>StartCalendarInterval</key>
  <dict><key>Hour</key><integer>3</integer><key>Minute</key><integer>0</integer></dict>
  <key>StandardOutPath</key><string>/path/to/logs/postie-live.log</string>
  <key>StandardErrorPath</key><string>/path/to/logs/postie-live.log</string>
</dict>
</plist>
```

## Every night with GitHub Actions

This repository has the workflow in [live.yml](../.github/workflows/live.yml), and [CI](ci.md#nightly-live-checks) has the setup steps. In short: create the environment `live` and limit it to the default branch, add the settings to it as secrets, then set the repository variable `LIVE_ENABLED` to `true`. This is the part that matters if you write your own. The runner needs no packages, so there is no install step.

```yaml
name: Nightly live checks
on:
  schedule:
    - cron: "17 16 * * *"
  workflow_dispatch:
permissions: {}
concurrency:
  group: live-checks
  cancel-in-progress: false
jobs:
  live:
    if: github.event_name != 'schedule' || vars.LIVE_ENABLED == 'true'
    runs-on: ubuntu-latest
    timeout-minutes: 60
    environment: live
    permissions:
      contents: read
    steps:
      - uses: actions/checkout@<full commit hash>
        with:
          persist-credentials: false
      - uses: actions/setup-node@<full commit hash>
        with:
          node-version: 22
          package-manager-cache: false
      - run: node test/live/run.mjs --report live-report.json
        env:
          LIVE_URL: ${{ secrets.LIVE_URL }}
          LIVE_CLIENT_ID: ${{ secrets.LIVE_CLIENT_ID }}
          LIVE_REFRESH_TOKEN: ${{ secrets.LIVE_REFRESH_TOKEN }}
          LIVE_ALLOWED_HOSTS: ${{ secrets.LIVE_ALLOWED_HOSTS }}
          LIVE_ALLOWED_ADDRESSES: ${{ secrets.LIVE_ALLOWED_ADDRESSES }}
          LIVE_DENIED_HOSTS: ${{ secrets.LIVE_DENIED_HOSTS }}
          LIVE_EXPECT_VERSION: ${{ secrets.LIVE_EXPECT_VERSION }}
      - if: always()
        uses: actions/upload-artifact@<full commit hash>
        with:
          name: live-report
          path: live-report.json
          if-no-files-found: warn
```

The workflow in this repository also names a missing secret before it starts, and keeps an issue open while the checks fail. The runner itself refuses to start without its required settings, so this sample fails too.

Each run gets a new refresh token, which this job cannot keep. The stored one goes on working as long as nothing uses a newer one. Sign in separately for each place that runs the tests, and do not share one token between a computer and a workflow.

## Check the runner itself

```sh
node test/live/local.mjs
npx vitest run test/live-runner.test.ts
```

The first command needs the project's packages and no accounts. It starts the real Worker on a free loopback port with fake providers, links accounts through the sign-in and consent pages, signs the runner in with `bootstrap.mjs` and runs `run.mjs` as a separate process. All outgoing requests are answered locally. The scenarios cover every switch on, the switches as installed, every tool off, a provider that ignores a change, an interrupted run, a relink and an account that is not allowed. Add `--verbose` to print every result. A pass shows that the runner works. It does not show that a provider does.
