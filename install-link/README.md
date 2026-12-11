# Install link

A small Worker, separate from the Postie server, that serves `/install.md`: the current [AI-AUTO-SETUP.md](../AI-AUTO-SETUP.md) from the main branch on GitHub. A coding agent fetches it and follows it, so the instructions can change without anyone copying a new prompt. Each fetch is counted by where the link was posted.

Nobody running their own Postie needs this. It only matters if you publish the setup prompt and want to know which posts people came from.

## What it does

- `GET /install.md` returns the page as `text/markdown`. The copy from GitHub is held for 5 minutes. If GitHub can't be reached it serves the last good copy, then the copy bundled at deploy time.
- Every other path is a 404.
- Tag a link with `?src=linkedin` or `?utm_source=linkedin`, plus `utm_medium` and `utm_campaign` if you like.

## What is collected

One data point per fetch, with 5 values:

| Value | What it holds |
|---|---|
| Source | `src` or `utm_source`, if it is on the list in `src/core.ts` (`linkedin`, `readme`, `medium` and so on). Anything else is stored as `other`, and no tag as `none`. |
| Medium | `utm_medium`, kept only if it is 1 to 32 characters of `a-z`, `0-9`, `_` or `-`. Otherwise `other`. |
| Campaign | `utm_campaign`, same rule. |
| Client | One of `claude`, `chatgpt` (which includes Codex), `curl`, `browser` or `other`, worked out from the user agent. |
| Country | The 2-letter country Cloudflare gives for the request, or `XX`. |

Not collected: IP addresses, the user agent itself, cookies, referrers, or anything that ties 2 fetches together. The Worker sets no cookie.

To add a source, add it to `SOURCES` in `src/core.ts` and deploy again.

## Deploy

From this folder. The main repository's `npm install` already provides the tools, or run `npm install` here.

```bash
npx wrangler deploy --domain <your-hostname>
```

The hostname has to be in a zone on the same Cloudflare account. Wrangler creates the DNS record and certificate for it. Leave `--domain` off to try it on `workers.dev` first. The Analytics Engine dataset `postie_install_fetches` is created by the first write.

Check it:

```bash
curl -i "https://<your-hostname>/install.md?src=readme"
```

The `x-install-copy` header says which copy was served: `github`, `cache`, `stale` or `bundled`.

## Read the numbers

Data sits in Workers Analytics Engine for 3 months. The Workers Free plan includes 100,000 data points written and 10,000 queries per day.

Make an API token with the Account Analytics Read permission, then query the SQL API. Fetches per source over the last 30 days:

```bash
curl "https://api.cloudflare.com/client/v4/accounts/$CLOUDFLARE_ACCOUNT_ID/analytics_engine/sql" \
  --header "Authorization: Bearer $CLOUDFLARE_API_TOKEN" \
  --data "SELECT blob1 AS source, SUM(_sample_interval) AS fetches FROM postie_install_fetches WHERE timestamp > NOW() - INTERVAL '30' DAY GROUP BY source ORDER BY fetches DESC"
```

Fetches per day and source:

```bash
curl "https://api.cloudflare.com/client/v4/accounts/$CLOUDFLARE_ACCOUNT_ID/analytics_engine/sql" \
  --header "Authorization: Bearer $CLOUDFLARE_API_TOKEN" \
  --data "SELECT toStartOfInterval(timestamp, INTERVAL '1' DAY) AS day, blob1 AS source, SUM(_sample_interval) AS fetches FROM postie_install_fetches WHERE timestamp > NOW() - INTERVAL '30' DAY GROUP BY day, source ORDER BY day, fetches DESC"
```

The columns are `blob1` source, `blob2` medium, `blob3` campaign, `blob4` client and `blob5` country. Use `SUM(_sample_interval)` rather than `COUNT()`, as Analytics Engine samples at high volume.

A fetch is not an install. One person's agent may fetch the page more than once, and link previews and crawlers fetch it too.

## Google Analytics (optional)

Agents don't run page scripts, so the ordinary Google Analytics tag never sees these fetches. The Worker can send each one to a GA4 property through the Measurement Protocol instead. It is off unless both secrets are set:

```bash
npx wrangler secret put GA_MEASUREMENT_ID
```

```bash
npx wrangler secret put GA_API_SECRET
```

The measurement ID is on the web data stream in GA4 Admin, and the API secret is made under Measurement Protocol API secrets on the same stream.

Each fetch is sent as an `install_fetch` event with `fetch_source`, `fetch_medium`, `fetch_campaign` and `client_family`, next to a `campaign_details` event carrying the source, medium and campaign, and the country. Register the 4 parameters as custom dimensions in GA4 to report on them. The request goes from Cloudflare to Google, so Google sees no visitor address, and each fetch gets a new random client ID, so GA4 counts every fetch as a new user.

## Tests

```bash
npm run check
```

Runs the type check, the unit tests and a dry-run build. The tests use no network.
