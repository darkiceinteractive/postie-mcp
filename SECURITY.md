# Security

Postie can access linked Google, Microsoft and Zoho accounts. Please report suspected security issues privately.

## Reporting a problem

On GitHub, open **Security** in this repository and choose **Report a vulnerability**. Explain what you found, how to reproduce it and what might be affected. Leave credentials, personal information and account content out of the report.

You'll get a reply within a few days. Fixes ship as a new release, and running `npx postie-mcp` again updates a deployment.

## How it is put together

- Each installation has its own provider apps and one shared set of linked accounts. Everyone in the owner list can manage those accounts. Postie checks the owner list again on every MCP request.
- MCP clients sign in with OAuth and PKCE. Consent covers all connector addresses on the installation, including any access enabled later. An area address narrows the tools on that route. The same token works on the combined route. Use `POSTIE_AREAS` to restrict the whole installation.
- The server checks the installed areas, provider grants and each account's group and tool switches on every call. Some grants cover multiple areas, such as Microsoft's `Files.ReadWrite`. Check the switches after linking. File changes and some other edits default to on. Mail sending, chat sending, file sharing, invitations and text or cell replacement default to off. Mail must go through a draft before sending.
- If several accounts share an email address, use a unique alias to select one. The explicit `default` selector follows the account marked as default.
- Postie encrypts stored provider refresh tokens with AES-GCM using `TOKEN_KEY`, a random IV per record and the account ID as additional data. Stored Zoho access tokens, provider app secrets saved through the accounts page and webhook signing secrets are also encrypted.
- The account page sets a strict Content Security Policy, checks the Origin of every change, and uses a signed `__Host-` session cookie.
- Postie passes message bodies to the requesting client. With [event subscriptions](docs/events.md), it stores callback addresses, subscription filters and cursors. Queued mail notifications can contain account and message identifiers, sender, recipients, subject and date. They exclude message bodies. Calendar change notices use a snapshot hash and omit event text. Unsubscribing stops further dispatches. A request already sent may still arrive.
- With browser setup, treat `SETUP_CODE` as the master secret. Postie derives an encryption key from it to store the owner address, Google app credentials and generated token key. Failed attempts are limited to 10 per address and 100 overall per hour. Changing a working setup after the owner signs in also requires an owner session. Losing the encryption key can require relinking accounts, restoring app credentials and subscribing again. The command-line installer uses separate Worker secrets.

## Out of scope

Issues that require prior control of the installation or the owner's sign-in account.
