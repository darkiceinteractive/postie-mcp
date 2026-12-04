# Security

Postie holds access to mailboxes, so reports are taken seriously.

## Reporting a problem

Please don't open a public issue for a vulnerability. Use GitHub's private reporting on this repository: Security, then "Report a vulnerability". Say what you found, how to reproduce it and what an attacker could do with it.

You'll get a reply within a few days. Fixes ship as a new release, and running `npx postie-mcp` again updates a deployment.

## How it is put together

- Each person runs their own copy with their own Google OAuth client. There is no shared service and no shared credentials.
- Only the addresses in the `OWNER_EMAILS` secret can sign in to the account page or authorise a client. The check is repeated on every MCP request.
- Google refresh tokens are encrypted with AES-GCM using the `TOKEN_KEY` secret, with a random IV per record and the Google account id bound as additional data.
- MCP clients sign in with OAuth 2.1 and PKCE. The consent page names the client and where access will be sent.
- Tool permissions are decided on the server from the scopes Google granted and the switches on the account page. Sending is off by default and only happens through a draft.
- The account page sets a strict Content Security Policy, checks the Origin of every change, and uses a signed `__Host-` session cookie.
- Mail content is passed through to the client that asked for it and is not stored.
- Set up with the button, there is one Worker secret, `SETUP_CODE`. The owner address, the Google client ID and secret and a generated token key are stored in the server's own storage, encrypted with AES-GCM under a key derived from `SETUP_CODE`. Treat `SETUP_CODE` as the master secret for that copy. Wrong setup codes are limited to 10 an hour, and once the owner has signed in, changing the setup also needs the owner's session. Set up with the command, the four values are separate Worker secrets and nothing is stored this way.

## Out of scope

Anything that needs control of the owner's Cloudflare or Google account, since those already give full access.
