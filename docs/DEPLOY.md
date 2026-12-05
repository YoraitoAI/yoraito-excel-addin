# Deploy

The service is a single container. Railway builds it from the `Dockerfile`, health-checks `/api/health`, and gives it a public HTTPS domain.

## First deploy

```bash
# From the repository root
railway login
railway init --name yoraito-excel
railway add --service web
railway up --service web
railway domain --service web
```

Copy the generated domain (for example `yoraito-excel-production.up.railway.app`) and set it as the canonical origin:

```bash
railway variable set PUBLIC_BASE_URL=https://yoraito-excel-production.up.railway.app --service web
railway redeploy --service web
```

Check:

```bash
curl -s https://yoraito-excel-production.up.railway.app/api/health
curl -sI https://yoraito-excel-production.up.railway.app/manifest.xml
```

The manifest must contain the same HTTPS origin in `SourceLocation`, `IconUrl`, `SupportUrl` and `AppDomains`.

## Deploy from GitHub

If the Railway workspace has the GitHub app installed for `YoraitoAI`:

```bash
railway add --repo YoraitoAI/yoraito-excel-addin --branch main --service web
```

Then every push to `main` deploys. If the GitHub app is not installed, use `railway up` from a clean checkout; it uploads the working directory and builds the same Dockerfile.

## Region

Set the service region in the Railway project settings. The pilot is in the United States. Railway's available regions change; pick the closest region that satisfies the firm's data-processing agreement, and update the privacy note if it changes.

The service does not use a database or a volume. Moving regions is a redeploy, not a migration.

## Custom domain

Add `excel.yoraito.ai` in Railway:

```bash
railway domain excel.yoraito.ai --service web
```

Create the DNS record Railway returns. With Cloudflare, use a `CNAME` to the Railway target and set the proxy to **DNS only** while the certificate is issued; after Railway shows the certificate as active, the proxy can be enabled if the firm requires it. Keep `PUBLIC_BASE_URL=https://excel.yoraito.ai`.

## Environment

| Variable | Default | Notes |
|---|---:|---|
| `PUBLIC_BASE_URL` | request host | Set this in production |
| `YORAITO_MAX_FILE_MB` | 40 | Per file |
| `YORAITO_MAX_REQUEST_MB` | 90 | Combined |
| `YORAITO_MAX_CHANGES` | 500 | Returned changes cap |
| `YORAITO_RATE_LIMIT_PER_HOUR` | 120 | Per client address |
| `YORAITO_MAX_CONCURRENCY` | 2 | Simultaneous comparisons |
| `YORAITO_PARSE_TIMEOUT_S` | 120 | Engine parse deadline |
| `YORAITO_MAX_CELLS` | 5000000 | Engine cell limit |
| `YORAITO_LOG_LEVEL` | INFO | Engine log level |

Do not set `YORAITO_LOG_FILE` in production. Logs go to stdout and Railway captures them.

## Operations

```bash
railway logs --service web
railway status --service web
railway redeploy --service web
```

The service is stateless. A restart drops in-flight comparisons; the client sees a network error and can retry. No workbook survives a restart because the temporary directory is deleted in a `finally` block.

To roll back, deploy the previous commit:

```bash
git checkout <previous-commit>
railway up --service web
```

Or use the Railway dashboard's redeploy action on an earlier deployment.

## Resource sizing

A 700 KB workbook with ~2,000 changes compares in about 5–6 seconds on the current instance. A 7 MB workbook can take longer and use several hundred MB of memory. Keep concurrency at 2 unless the plan has enough memory; raising it without a memory limit is how a public endpoint falls over.

If usage grows, add a queue or a dedicated worker before raising concurrency. The API is synchronous today on purpose: one request, one comparison, one deletion.

## Before a public launch

- Point the service at a branded domain and update `PUBLIC_BASE_URL`.
- Update the privacy note with the final region and hosting entity.
- Add uptime monitoring on `/api/health`.
- Set a Railway usage alert.
- Decide whether to keep the service public or require an API key for non-AppSource clients.
- For firms that need tenant isolation, deploy the same image into their Azure subscription and point their manifest at it.
