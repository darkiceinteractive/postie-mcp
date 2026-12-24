# Troubleshooting

Find what you see, then follow the fix. For a quick check of a server, run:

```bash
npx postie-mcp doctor --url https://<your-address>
```

It reports the first step that needs attention.

## Setting up

| What you see | What to do |
|---|---|
| "Google hasn't verified this app" | Expected, as it is your own Google app. Choose Advanced, then continue, and tick every permission. |
| `redirect_uri_mismatch` | A redirect URI doesn't match your address exactly. In the Google client, check both `https://<your-address>/login/callback` and `https://<your-address>/google/callback`. |
| Publish app is greyed out | Fill in all 3 Branding fields in the Google console first, then save. |
| "Not allowed" when you sign in | You picked a Google account that isn't the owner address. Sign in again with the owner address. |
| Microsoft says the redirect URI doesn't match | A new app can take a minute or two to be ready. Wait and try again, then check the URI ends in `/microsoft/callback`. |

## Mailboxes

| What you see | What to do |
|---|---|
| "Sign in again" about a week after setup | The Google app is still in Testing, where sign-ins expire after 7 days. Open Audience in the Google console, choose Publish app, then add the mailbox again. |
| "Sign in again" at another time | Access was revoked or has expired. Add the mailbox again. |
| "Needs permissions" | A box was left unticked on the consent screen. Add the mailbox again and tick them all. |
| A Google Workspace account is refused | The administrator has to allow your app. In the Admin console: Security, Access and data control, API controls, Manage App Access, Configure new app. Enter your OAuth client ID and mark it Trusted. |
| A Microsoft 365 account is refused | The organisation's administrator has to approve your Entra app. |
| Microsoft mailboxes all stop working | The Entra client secret may have expired (they last 24 months at most). Add a new one on the accounts page. |

## In your AI client

| What you see | What to do |
|---|---|
| A tool is missing, such as sending | Switch it on for at least one account, then start a new chat. |
| A new mailbox is missing | Ask your AI to list your accounts. On the accounts page, check it shows as Working, that Read is on, and press Check. |
| Fewer results when searching every account | On the free Workers plan a request can make 50 outgoing calls, shared between your accounts. Search one account by name for full results, or use the paid Workers plan and raise [`SUBREQUEST_BUDGET`](cli.md#server-settings). |
| Search misses very recent Outlook mail | Outlook can take a few minutes to index new mail. Use `is:unread in:inbox`, which reads the folder directly. |
| You've lost the accounts page address | Ask your AI "which accounts do I have linked?", or find the Worker under Workers and Pages in the Cloudflare dashboard. |

For new mail events, see [events](events.md#help).

## Good to know

- An unverified Google app can be used by up to 100 Google accounts. For your own use you don't need to submit it for verification.
- With `all`, a search covers up to 10 accounts in one request, and new mail checks and events up to 11 on the default [`SUBREQUEST_BUDGET`](cli.md#server-settings). With more accounts, name one at a time or raise it.
- Changing `SETUP_CODE` in Cloudflare resets setup. You enter the Google values, and the Microsoft app if you use one, and add each mailbox again. Event subscriptions are cleared, so clients subscribe again.
- Search on Microsoft accounts uses Outlook search, so some Gmail operators match differently. The supported ones are in the [tool reference](tools.md#search).

## Removing Postie

1. On the accounts page, remove each mailbox. This deletes its token, and revokes it at Google.
2. For Microsoft mailboxes, also remove the app in the account's own app permissions, as Microsoft gives an app no way to revoke its own access.
3. Remove the connector from each AI client.
4. Delete the Worker from your Cloudflare account.
5. Delete the Google Cloud project, and the Entra app if you made one.

## Still stuck?

[Open an issue](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=bug_report.yml) with what you did and what you saw. Leave out email addresses, tokens and secrets. For a security problem, follow [SECURITY.md](../SECURITY.md) instead.
