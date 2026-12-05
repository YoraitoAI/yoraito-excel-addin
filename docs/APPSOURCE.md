# AppSource submission pack

Everything Microsoft's reviewers need, plus the listing copy. The add-in is live on the Railway pilot domain; a Partner Center account and a Microsoft 365 tenant are the remaining account steps.

## Listing

**Name:** Yoraito Model Diff

**Tagline (short):** Compare two versions of an Excel model and see what changed.

**Summary:** Yoraito compares two versions of an Excel workbook — values, formulas, inserted rows, renamed sheets and broken checks — and gives the reviewer a ranked result, a full HTML report and a highlighted workbook.

**Description:**

> Excel tells you a cell changed. It does not tell you whether the change matters.
>
> Yoraito Model Diff compares two versions of a financial model and shows:
>
> - values that moved and formulas that changed behind them;
> - rows and columns inserted, deleted or moved, reported once instead of as hundreds of false cell changes;
> - sheets added, removed or renamed;
> - formulas that lost a reference, read a blank inserted row, or changed without their saved value moving;
> - changes that feed ten or more downstream cells, ranked first.
>
> Open the newer workbook, click **Yoraito → Compare versions**, choose the older file, and review. Download a self-contained HTML report, a JSON result, or the newer workbook with changes painted in green, red and amber. The same engine powers the Yoraito CLI and the Claude Desktop extension.
>
> Your files are not kept. The two workbooks are processed for one request in a private temporary directory and deleted immediately. No account. No training. No file library.

**Categories:** Finance, Productivity, Business intelligence.

**Supported products:** Excel on Windows, Excel on Mac, Excel on the web.

**Languages:** English (United States). The engine reads workbooks in any language; the pane is English for the first release.

**Support URL:** `https://<domain>/support`

**Privacy policy URL:** `https://<domain>/privacy`

**Terms of use:** link to the AGPL license and the support page; add a short terms page before submission if Partner Center requires a separate URL.

**Pricing:** Free during the pilot. The add-in has no in-app purchase.

**Test account:** None. The add-in does not require sign-in. Reviewers can click **Try a sample comparison** and see a complete result without uploading a file.

## Review instructions

Give these steps to the validation team:

1. Install the manifest in Excel (sideload or admin center).
2. Open any workbook, or a blank workbook.
3. On the Home tab, open **Yoraito → Compare versions**.
4. Click **Try a sample comparison**.
5. Confirm the pane shows a result: 11 changes, 8 cell changes, 1 item to review, the structure line ("Rows 11–12 inserted on P&L · Sheet added: Scenarios · Sheet renamed: Assumptions → Drivers").
6. Click **Download full report (HTML)** and open the downloaded file.
7. Click **Download highlighted workbook** and open it in Excel. The newer workbook has a summary sheet and painted changes.
8. To test a real pair, choose two `.xlsx` files in the pane. The first is the before version and the second is the after version. In Excel, the open workbook is captured automatically and the picked file is the other side.

No credentials, no tenant, no OneDrive connection and no local server are required for review. The sample button is the fastest path.

## Permission justification

`ReadDocument` is the only Office permission. The pane reads the open workbook through `Office.context.document.getFileAsync` so the accountant does not have to find and upload the file they already have open. The second file is chosen explicitly through a file input. The add-in does not write to the workbook.

No Microsoft Graph permission is requested in version 1.0. A future OneDrive/SharePoint picker will request delegated `Files.Read.All` or `Sites.Read.All` with admin consent, and the listing will be updated before that version ships.

## Data handling statement for review

- The task pane and API are served from one public HTTPS origin.
- Uploads are written under server-chosen names in a private temporary directory.
- The directory is deleted before the response finishes.
- The service does not use a database, object storage or a queue.
- Logs contain request time, path, status, file sizes, a random comparison reference and change counts. They do not contain workbook names, cell contents or formulas.
- The only third-party script is Office.js from `appsforoffice.microsoft.com`.
- The only hosting processor is Railway.
- No AI provider receives the workbooks. The AI summary feature is disabled.

## Assets needed

| Asset | Size | Notes |
|---|---|---|
| Icon | 32×32 and 80×80 PNG | In `web/assets/`; already used by the manifest |
| Screenshot 1 | 1366×768 or larger | Task pane with the sample result: "11 changes", checks notice, biggest changes |
| Screenshot 2 | 1366×768 or larger | Downloaded HTML report |
| Screenshot 3 | 1366×768 or larger | Highlighted workbook with the summary sheet |
| Demo video | optional | 30–60 seconds: open, sample, report |

Take screenshots in Excel on Windows or Mac, not in a browser, so reviewers see the ribbon and pane in context.

## Partner Center steps

1. Create or sign in to a Microsoft Partner Center account at <https://partner.microsoft.com>.
2. Complete the publisher profile and identity verification. This can take several days.
3. Go to **Marketplace offers → Office add-ins → New offer**.
4. Upload `manifest.xml` from `https://<domain>/manifest.xml` (download it first).
5. Fill the listing fields above, upload the icon and screenshots, and set the privacy and support URLs.
6. Add the review instructions and confirm that no test account is needed.
7. Submit. Validation typically takes weeks and may come back with questions; answer in the Partner Center thread.
8. When approved, the add-in appears in AppSource and in Excel's **Insert → Add-ins** store.

Microsoft may charge a fee or require a specific legal entity for a marketplace listing. Check the current Partner Center terms; this repository cannot create the account or complete identity verification.

## Pre-submission checklist

- [ ] Branded HTTPS domain (for example `excel.yoraito.ai`) with a valid certificate.
- [ ] `PUBLIC_BASE_URL` set to that domain and `manifest.xml` regenerated.
- [ ] Privacy note updated with the final hosting entity and region.
- [ ] Support page has a working email and a response expectation.
- [ ] Terms of use URL, if required by Partner Center.
- [ ] Manifest validates with `npx office-addin-manifest validate manifest.xml`.
- [ ] Sample comparison works in Excel on Windows, Mac and the web.
- [ ] HTML, XLSX and JSON downloads work in Excel's webview.
- [ ] A blank workbook, a `.xlsm` workbook and a 30 MB workbook do not break the pane.
- [ ] Error states checked: no file, both files the same, unsupported `.xls`, service offline.
- [ ] Screenshots taken in Excel.
- [ ] Company identity verification complete.
- [ ] No client data in the repository, screenshots, logs or sample files.
