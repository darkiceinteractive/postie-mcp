# Commands and settings

The installer, `npx postie-mcp`, deploys Postie to your own Cloudflare account and helps you finish the setup. It needs Node.js 22.12 or newer.

## Guided setup

```bash
npx postie-mcp
```

It checks your Cloudflare sign-in, deploys the server, walks you through the Google steps with the exact values for your address, stores your secrets, checks the server answers and shows how to connect your AI client.

To update a server you set up this way, run `npx postie-mcp@latest`. It keeps your settings and linked accounts. For a server set up with the button, see [updating](#updating).

## Commands for scripts and agents

Every other command prints one JSON object, with `ok` and `next_action`, so a script or a coding agent can run the setup one step at a time.

| Command | What it does |
|---|---|
| `check` | Checks Node.js, Wrangler and your Cloudflare sign-in |
| `deploy` | Shows what will be deployed. Add `--yes` to deploy it |
| `google-steps --url <url>` | The Google Cloud steps, with the values for your server |
| `microsoft-steps --url <url>` | The Microsoft Entra steps, with the values for your server |
| `secrets` | Stores your secrets, read from the environment or from JSON with `--stdin` |
| `verify --url <url>` | Checks a running server |
| `doctor --url <url>` | Runs `check` and `verify` and reports the first broken step |
| `connect --url <url>` | Steps for each AI tool found on this computer |

| Option | What it does |
|---|---|
| `--name <worker>` | The Worker name, if you don't want the default `postie` |
| `--rotate-token-key` | With `secrets`, replaces the encryption key. Every mailbox then has to be added again |
| `--help`, `--version` | Help, and the installed version |

Exit codes: `0` ok, `1` a check failed, `2` a usage error.

```bash
npx postie-mcp doctor --url https://postie.example.workers.dev
```

Secret values are never accepted as arguments and never printed.

## Server settings

The guided setup or the setup page fills in the first four for you. The rest are optional, apart from `SETUP_CODE`, which the button asks for. Add optional ones in the Cloudflare dashboard as type Secret, so they stay when you update.

| Name | What it is |
|---|---|
| `OWNER_EMAILS` | Google addresses allowed to sign in, separated by commas |
| `TOKEN_KEY` | The encryption key for stored tokens: base64 of 32 random bytes |
| `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET` | Your Google OAuth client |
| `SETUP_CODE` | Used with the Deploy to Cloudflare button in place of the four above. You enter the owner address and Google values on the setup page, and the encryption key is made for you |
| `MICROSOFT_CLIENT_ID`, `MICROSOFT_CLIENT_SECRET` | Optional. Your Microsoft Entra app, if you'd rather not paste it on the accounts page |
| `PUBLIC_URL` | Optional on Cloudflare. The public HTTPS address of the server |
| `SUBREQUEST_BUDGET` | Optional. How many outgoing calls one request may make, from 30 to 5000. The default of 36 suits the free Workers plan. Raise it on the paid plan for fuller results when searching every account |

## Updating

Update the same way you set up:

- **With the command:** run `npx postie-mcp@latest`. If you used `--name`, pass the same name again.
- **With the button:** bring the latest version of this repository into your copy on GitHub, and Cloudflare redeploys it.

Either way your settings and linked accounts stay.

## Self-hosting with Docker

Postie also runs on Cloudflare's open source runtime, `workerd`, outside Cloudflare. The repository has a `Dockerfile` for it. This route is experimental.

```bash
docker build -t postie .
```

Give the container `OWNER_EMAILS`, `TOKEN_KEY`, `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET` and `PUBLIC_URL` as environment variables. It listens on port 8787 and keeps its data in `/data`. `PUBLIC_URL` has to be an HTTPS address your AI client can reach, and the server refuses requests until it is set.
