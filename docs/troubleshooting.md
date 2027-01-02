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
| Zoho says the redirect URI is invalid, or the client isn't found | The client has to be a Server-based Application with the redirect URI `https://<your-address>/zoho/callback`. In the client's Settings, tick "use the same OAuth credentials for all data centers" and turn on the US data centre (zoho.com) plus every region where you have mailboxes. |
| `invalid_client` | The provider refused the app's client ID or secret. Check them before you add accounts again. For Microsoft, the secret has most likely expired, see [accounts](#accounts). |
| The installer stops and says the server was set up in the browser | You used the button for this server. Update it through your copy on GitHub, see [updating](cli.md#updating). |
| The installer stops and says the secrets don't show how the Worker was set up | The Worker exists but has no `TOKEN_KEY` secret, so it may keep its own key. If you used the button, update it through your copy on GitHub. If Cloudflare shows `SETUP_CODE` or `TOKEN_KEY` as plain text, save it as type Secret with the same value and run the installer again. If the Worker was never set up, [set a new key](setup.md#replacing-the-token-key). |
| The installer stops because it can't check for an existing server | Sign in with `npx wrangler login`. With several Cloudflare accounts, set `CLOUDFLARE_ACCOUNT_ID`. Then run it again. |
| `deploy` stops and asks for areas | Pass the full list you want to keep, such as `--areas mail,calendar`, or `all`. |

## Accounts

| What you see | What to do |
|---|---|
| "Sign in again" about a week after setup | The Google app is still in Testing, where sign-ins expire after 7 days. Open Audience in the Google console, choose Publish app, then add the account again. |
| "Sign in again" at another time | Access was revoked or has expired. Add the account again. |
| "Needs permissions" | A box was left unticked on the consent screen. Add the account again and tick them all. |
| "Cannot be read" | The saved sign-in can't be read with the server's current `TOKEN_KEY`. Restore the previous key and the account works again. If you no longer have it, add the account again. |
| An area's icon is grey with a dashed outline | The account hasn't been given that permission yet. Choose **Request permissions**, or **Areas** and then **Allow**. |
| An area's icon is faint | That area isn't available for the account's provider, region or type. See [provider coverage](provider-coverage.md). |
| A Google Workspace account is refused | The administrator has to allow your app. In the Admin console: Security, Access and data control, API controls, Manage App Access, Configure new app. Enter your OAuth client ID and mark it Trusted. |
| A Microsoft 365 account is refused | The organisation's administrator has to approve your Entra app. |
| A Zoho account is refused as unsupported | Its data centre isn't one Postie supports: US, EU, India, Australia, Japan, Canada, Saudi Arabia and the UAE. |
| Microsoft accounts all stop working, with "Microsoft refused the app secret" | The Entra client secret has expired (they last 24 months at most) or was replaced. Create a new one in Entra and save it on the accounts page under **Provider apps**, or as `MICROSOFT_CLIENT_SECRET` if you set it on the server. Don't add the accounts again. |

## In your AI client

| What you see | What to do |
|---|---|
| A tool is missing | Check the area is installed (see [areas](cli.md#areas)) and that the connector address covers it. Sending mail needs `/mcp` or `/mcp/mail`. If you changed the address or the installed areas, reconnect or start a new chat. |
| A tool is refused | The message names the cause. Check the account's switch for the group, the tool itself and the provider permission on the accounts page. Changes apply on the next call. |
| The connector address gives a 404 | The area isn't installed, or the path is wrong. |
| An error names an argument | A tool refuses an input it doesn't list. Remove it from a saved prompt or script. Inputs are in the [tool reference](tools.md). |
| A new account is missing | Ask your AI to list your accounts. On the accounts page, check it shows as Working, that Read and account lookup are on, and press Check. |
| You can't tell what is allowed | Ask your AI to check Postie's status. On `/mcp` and `/mcp/smart`, `postie_status` says what is installed, linked, allowed and switched on. |
| "may have been sent" | The answer to a send was lost. Check Sent before you send or write it again. |
| Fewer results when searching every account | On the free Workers plan a request can make 50 outgoing calls, shared between your accounts. Search one account by name for full results, or use the paid Workers plan and raise [`SUBREQUEST_BUDGET`](cli.md#server-settings). |
| Search misses very recent Outlook mail | Outlook can take a few minutes to index new mail. Use `is:unread in:inbox`, which reads the folder directly. |
| You've lost the accounts page address | Ask your AI "which accounts do I have linked?", or find the Worker under Workers and Pages in the Cloudflare dashboard. |

For new mail and calendar events, see [events](events.md#help).

## Good to know

- An unverified Google app can be used by up to 100 Google accounts. For your own use you don't need to submit it for verification.
- With `all`, a search covers up to 10 accounts in one request, and so do the other reads that take `all`. With more accounts, name one at a time. New mail checks and events cover up to 11 at once on the default [`SUBREQUEST_BUDGET`](cli.md#server-settings), and take the next ones in turn after that.
- Changing `SETUP_CODE` in Cloudflare resets setup. You enter the Google values, and the Microsoft app and Zoho client if you use them, and add each account again. Event subscriptions are cleared, so clients subscribe again.
- Outlook and Zoho search differently from Gmail. [Provider coverage](provider-coverage.md#search) says which operators work where.

## Removing Postie

1. On the accounts page, remove each account. This deletes its saved sign-in, then asks Google or Zoho to revoke it. If the page says that was not confirmed, remove the app in that provider's account settings.
2. For Microsoft accounts, also remove the app in the account's own app permissions, as Microsoft gives an app no way to revoke its own access.
3. Remove the connector from each AI client.
4. Delete the Worker from your Cloudflare account.
5. Delete the Google Cloud project, and the Entra app and Zoho client if you made them.

## Still stuck?

[Open an issue](https://github.com/darkiceinteractive/postie-mcp/issues/new?template=bug_report.yml) with what you did and what you saw. Leave out email addresses, tokens and secrets. For a security problem, follow [SECURITY.md](../SECURITY.md) instead.
