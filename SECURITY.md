# Security

## Reporting a vulnerability

Email `security@yoraito.ai` with a description, the affected URL or commit, and a minimal reproduction. Do not attach a client workbook. Do not open a public issue for a vulnerability or a credential.

We will acknowledge within three working days and tell you whether the report is in scope and what we plan to do.

## Scope

The hosted service at the Railway domain, the task pane, the manifest and the comparison API in this repository.

The engine itself lives in [YoraitoAI/yoraito-model-diff](https://github.com/YoraitoAI/yoraito-model-diff); report engine bugs there unless they are exploitable through this service.

## What the service is designed to do

- Accept `.xlsx`, `.xlsm` and `.csv` up to 40 MB per file.
- Write uploads under server-chosen names in a private temporary directory.
- Delete the directory before the response finishes.
- Reject cross-site writes and non-allowlisted origins.
- Cap concurrency and rate-limit by client address.
- Never log workbook names, cell contents, formulas or file bytes.
- Serve no third-party scripts other than Office.js from Microsoft's CDN.
- Disable API docs and OpenAPI output.

## Known limits

- The service is a public endpoint. There is no user account or tenant isolation in the pilot; files are separated per request and deleted, not stored.
- Server logs and the hosting provider's logs may contain IP addresses and request metadata. See the [privacy note](https://yoraito-excel-production.up.railway.app/privacy) (replace with the production domain when it changes).
- The pilot runs in one region (United States). A firm with data-residency requirements should use the local extension or a firm-hosted deployment.
- A malicious workbook is still parsed by the engine. The engine applies zip-bomb, cell-count, size and time limits, but the parser is not a sandbox. Run the service with the container's memory limit and report parser issues upstream.

## Dependencies

`requirements.txt` pins the engine to a commit. The container installs only what is in that file. Dependabot and the upstream repository handle engine updates.
