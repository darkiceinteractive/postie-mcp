# Commands and settings

The installer, `npx postie-mcp`, deploys Postie to your own Cloudflare account and helps you finish the setup. It needs Node.js 22.12 or newer.

## Guided setup

```bash
npx postie-mcp
```

It checks your Cloudflare sign-in, asks which [areas](#areas) to install, deploys the server, walks you through the Google steps with the exact values for your address, stores your secrets, checks the server answers and shows how to connect your AI client. Before it deploys it shows the plan and waits for your yes.

To update a server you set up this way, see [updating](#updating). It stops without changing anything on a server set up with the button, on a Worker whose secrets don't show how it was set up, and when it cannot check whether a server already exists.

## Areas

Postie has nine areas: `mail`, `calendar`, `files`, `contacts`, `tasks`, `docs`, `sheets`, `slides` and `chat`. The guided setup asks for a list separated by commas, or `all`. Press Enter to install Mail only.

An area you leave out is switched off on the server, for every account. When you run the installer on a server you already have, name every area you want to keep. It doesn't read the areas already installed.

To skip the question, pass the list:

```bash
npx postie-mcp --areas mail,calendar,files
```

Installing an area doesn't give it access to anything. Each account still needs the provider's permission for it, see [services and permissions](setup.md#services-and-permissions).

## Commands for scripts and agents

Every other command prints one JSON object, with `ok` and `next_action`, so a script or a coding agent can run the setup one step at a time.

| Command | What it does |
|---|---|
| `check` | Checks Node.js, Wrangler and your Cloudflare sign-in |
| `deploy --areas <list>` | Shows what will be deployed. Add `--yes` to deploy it |
| `google-steps --url <url>` | The Google Cloud steps, with the values for your server. Add `--areas` to see only the APIs and scopes you need |
| `microsoft-steps --url <url>` | The Microsoft Entra steps, with the values for your server |
| `zoho-steps --url <url>` | The Zoho API Console steps, with the values for your server |
| `secrets` | Stores your secrets, read from the environment or from JSON with `--stdin` |
| `verify --url <url>` | Checks a running server |
| `doctor --url <url>` | Runs `check` and `verify` and reports the first broken step |
| `connect --url <url>` | Steps for each AI tool found on this computer |

| Option | What it does |
|---|---|
| `--areas <list>` | The areas to install, separated by commas, or `all`. Works with the guided setup, `deploy` and `google-steps`. `deploy` stops without it |
| `--name <worker>` | The Worker name, if you don't want the default `postie`. Use the same name for `deploy`, `secrets` and later updates |
| `--rotate-token-key` | With `secrets`, [replaces the encryption key](setup.md#replacing-the-token-key). Every account then has to be added again |
| `--allow-replace` | With `deploy`, needed only by a prerelease of the installer, to confirm it may replace a Worker |
| `--help`, `--version` | Help, and the installed version |

Exit codes: `0` ok, `1` a check failed or your approval is needed, `2` a usage error.

```bash
npx postie-mcp doctor --url https://postie.example.workers.dev
```

`secrets` takes `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET` and `OWNER_EMAILS`. `deploy` gives a new Worker its `TOKEN_KEY`. To choose that key yourself, set `TOKEN_KEY` in the environment for the `deploy` that creates the Worker, or for `secrets --rotate-token-key`. Unset it before you run plain `secrets`. Secret values are never accepted as arguments and never printed.

## Server settings

The guided setup or the setup page fills in the first four for you. The rest are optional, apart from `SETUP_CODE`, which the button asks for. Add optional ones in the Cloudflare dashboard, as type Secret for anything private. Variables and secrets set there stay when you update.

| Name | What it is |
|---|---|
| `OWNER_EMAILS` | Google addresses allowed to sign in, separated by commas |
| `TOKEN_KEY` | The encryption key for stored tokens: base64 of 32 random bytes |
| `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET` | Your Google OAuth client |
| `SETUP_CODE` | Used with the Deploy to Cloudflare button in place of the four above. You enter the owner address and Google values on the setup page, and the encryption key is made for you |
| `POSTIE_AREAS` | The installed [areas](#areas), separated by commas, or `all`. The installer sets it each time it deploys. Without it, as on a server set up with the button, all nine are offered. A list with a mistake in it switches every area off |
| `MICROSOFT_CLIENT_ID`, `MICROSOFT_CLIENT_SECRET` | Optional. Your Microsoft Entra app, if you'd rather not paste it on the accounts page |
| `ZOHO_CLIENT_ID`, `ZOHO_CLIENT_SECRET` | Optional. Your Zoho API Console client, if you'd rather not paste it on the accounts page |
| `PUBLIC_URL` | Optional on Cloudflare. The public HTTPS address of the server |
| `SUBREQUEST_BUDGET` | Optional. How many outgoing calls one request may make, from 30 to 5000. The default of 36 suits the free Workers plan. Raise it on the paid plan for fuller results when searching every account |
| `CALENDAR_PUSH` | Optional and experimental. Set it to `1`, with `PUBLIC_URL`, to let Google and Microsoft [tell the server about calendar changes](events.md#calendar-subscription-behaviour) |

If `POSTIE_AREAS` holds a list, an area added by a later version stays off until you add it.

## Updating

Update the same way you set up:

- **With the command:** run `npx postie-mcp@latest` and name every area you want to keep. If you used `--name`, pass the same name again.
- **With the button:** bring the latest version of this repository into your copy on GitHub, and Cloudflare redeploys it. Don't run the command on this server. It keeps its own encryption key, and the installer stops rather than replace it.

Either way your settings and linked accounts stay. Coming from 0.2, read [what changes](../CHANGELOG.md#upgrading-from-02) first. To go back, see [rollback](release.md#rollback).

Last, check the version. Sign in to the accounts page and look at the bottom. Postie 0.3.0 and earlier do not show the server version here. `npx postie-mcp@latest doctor --url https://<your-address>` prints the version of the installer to compare it with.

## Standalone with Docker

Postie also runs on Cloudflare's open source runtime, `workerd`, outside Cloudflare. The repository has a `Dockerfile` for it, which builds on x64 and arm64. This route is experimental.

```bash
docker build -t postie .
```

Give the container `OWNER_EMAILS`, `TOKEN_KEY`, `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET` and `PUBLIC_URL` as environment variables. You can give it a `SETUP_CODE` in place of the first four and finish on the setup page. Every other setting in the [table above](#server-settings) works here too. Settings are read when the server starts, so restart it after a change.

It listens on port 8787 and keeps its data in `/data`, so mount a volume there. `PUBLIC_URL` has to be a full HTTPS address your AI client can reach, such as `https://mail.example.com`, and the server refuses requests until it is set. A proxy or tunnel in front of the server can pass plain HTTP to it.

Without Docker, build and start it from a checkout as described in [CI](ci.md#what-each-job-proves).
