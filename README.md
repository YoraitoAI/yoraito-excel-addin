# Yoraito Model Diff for Excel

A hosted Excel add-in that compares two versions of a workbook — values, formulas, structure and broken checks — and returns a review an accountant can file.

The add-in is a task pane served over public HTTPS. There is no local server, no certificate, and nothing for the accountant to install beyond the manifest. The comparison engine is the same one used by the CLI, the MCP server and the Claude Desktop extension.

- **Public service:** `https://yoraito-excel-production.up.railway.app` (pilot)
- **Claude Desktop (local, no cloud):** [claude-v0.1.0 release](https://github.com/YoraitoAI/yoraito-model-diff/releases/tag/claude-v0.1.0)
- **License:** AGPL-3.0-only

## What the accountant sees

1. Open the newer workbook in Excel.
2. Click **Yoraito → Compare versions** on the Home tab.
3. Choose the older version from disk.
4. Review the changes, checks and high-impact cells.
5. Download the full HTML report or the newer workbook with changes painted in.

No account. No upload button. No Python. The task pane reads the open workbook through Office.js, sends both files to the service for one request, and renders the result.

## Data handling

- Files are written to a private temporary directory for one request.
- The directory is deleted before the response is finished.
- No database, no file store, no account, no advertising cookies, no training.
- Server logs contain the request time, status, file sizes, a random comparison reference, change counts and error traces. They do not contain workbook names, cell contents or formulas.
- Uploads are capped at 40 MB per file and 90 MB per request. The service compares two workbooks at a time and rate-limits abusive clients.

If a firm cannot send files to a cloud service, use the local Claude Desktop extension or ask about a firm-hosted deployment. The hosted add-in is the zero-install option; it is not the no-cloud option.

## Run locally

Requires Python 3.11+ and (for the sample builder) LibreOffice.

```bash
python -m venv .venv
. .venv/bin/activate
pip install -r requirements-dev.txt
uvicorn app.main:app --reload --port 8765
```

Open <http://127.0.0.1:8765/taskpane.html>. In a normal browser the pane shows two file pickers; inside Excel it reads the open workbook.

```bash
pytest
```

The sample workbooks are committed. Rebuild them with:

```bash
python scripts/make_samples.py
```

The script uses LibreOffice to recalculate formulas so the saved values are present when the engine reads the files.

## Deploy on Railway

The pilot project is `yoraito-excel` and the service is `web`. The repository has a `Dockerfile` and `railway.json`; Railway builds the image and health-checks `/api/health`.

```bash
railway link --project yoraito-excel --service web
railway up
railway domain
```

Set the public URL once the domain is known:

```bash
railway variable set PUBLIC_BASE_URL=https://<your-domain> --service web
```

`PUBLIC_BASE_URL` is used in the manifest and in the origin allowlist. Without it, the app falls back to the request host and forces HTTPS for non-local hosts.

Optional environment variables:

| Variable | Default | Purpose |
|---|---:|---|
| `PUBLIC_BASE_URL` | request host | Canonical HTTPS origin for the manifest |
| `YORAITO_MAX_FILE_MB` | 40 | Per-file upload limit |
| `YORAITO_MAX_REQUEST_MB` | 90 | Combined upload limit |
| `YORAITO_MAX_CHANGES` | 500 | Hard cap on changes returned by `/api/diff` |
| `YORAITO_RATE_LIMIT_PER_HOUR` | 120 | Per-IP request limit |
| `YORAITO_MAX_CONCURRENCY` | 2 | Simultaneous comparisons per process |
| `YORAITO_PARSE_TIMEOUT_S` | 120 (engine) | Workbook parse deadline |
| `YORAITO_MAX_CELLS` | 5,000,000 (engine) | Cell-count limit |

## Excel manifest

`GET /manifest.xml` renders the manifest with the current public URL. Download it from the landing page or:

```bash
curl -O https://<your-domain>/manifest.xml
```

For a test machine: Excel → **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in**. For a firm: Microsoft 365 admin center → **Settings → Integrated apps → Upload custom apps**.

The manifest requests `ReadDocument` only. It does not request Graph permissions, because the first version reads the open workbook through Office.js and the other file through a file picker. A OneDrive/SharePoint picker can be added later with delegated `Files.Read.All` or `Sites.Read.All` and admin consent.

## API

| Route | Purpose |
|---|---|
| `GET /api/health` | Liveness and engine version |
| `POST /api/diff` | Multipart `file_a`, `file_b`, optional `max_changes`; returns summary, checks, structure and a capped change list |
| `POST /api/export/{format}` | `html`, `xlsx`, `json`, `markdown`, `console`, `pdf`; re-runs the comparison |
| `GET /manifest.xml` | Office add-in manifest for the current origin |
| `GET /` | Public landing page |
| `GET /privacy`, `/support` | Policy and help |

`/api/diff` returns only the first `max_changes` cell changes (default 200). The full report is generated by `/api/export/html`; JSON export omits the full impact chains to keep the file small.

## Project layout

```
app/main.py              FastAPI app, upload handling, reports, manifest
app/config.py            Environment and paths
web/taskpane.html        Office.js task pane
web/app.js               Capture, compare, render, export
web/landing.html         Public landing page
web/privacy.html         Privacy note
web/support.html         Install and troubleshooting
web/style.css            Shared styles
manifest/                Office add-in manifest template
samples/                 Synthetic before/after workbooks
scripts/make_samples.py  Rebuild the samples (LibreOffice recalculation)
tests/test_app.py        API and manifest tests
```

## AppSource

`docs/APPSOURCE.md` contains the listing copy, test instructions, permission justification and validation checklist. The add-in is deliberately usable without a test account: a reviewer can click **Try a sample comparison** and see a result without uploading a client file.

A Partner Center account and Microsoft 365 tenant are still needed for a public listing. Those are account steps, not code steps.

## Security

Report issues to `security@yoraito.ai`. See [SECURITY.md](SECURITY.md). Do not open a public issue with a client workbook or a credential.

## License

AGPL-3.0-only. See [LICENSE](LICENSE) and [NOTICE](NOTICE). The comparison engine is part of the same AGPL project at [YoraitoAI/yoraito-model-diff](https://github.com/YoraitoAI/yoraito-model-diff).
