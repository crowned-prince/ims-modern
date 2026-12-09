# Build, run and acceptance-test guide

## Build computer requirements

- Windows 10/11 x64 and PowerShell 5.1+
- .NET 10 SDK
- Python 3.11 x64 via the `py` launcher (build-time only)
- Internet access during build for NuGet/Python package restore
- Microsoft x64 WebView2 Fixed Version runtime CAB from Microsoft's official WebView2 page
- 64-bit desktop Microsoft Excel only if Excel mode is needed on the client PC

## Build one portable app

1. Extract the unified source ZIP to a normal local folder.
2. Optionally put a **private** workbook copy at `Original\IMS.xlsm`; the public source ZIP intentionally omits the user's workbook.
3. Download the x64 WebView2 Fixed Version runtime CAB and run:

   ```powershell
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
   .\scripts\Prepare-WebView2Runtime.ps1 -CabPath "C:\Downloads\Microsoft.WebView2.FixedVersionRuntime.x64.cab"
   .\build.ps1
   ```

4. The portable folder and ZIP are created under `release\IMS-Unified-Portable\` and `release\IMS-Unified-Portable-win-x64.zip`.
5. Extract the ZIP and launch `Open IMS.vbs` or `Start IMS.cmd`. Keep all folders together. Do not start the frontend `index.html` on its own.

The build packages a self-contained .NET host, the PyInstaller DataBridge sidecar and the app-local WebView2 runtime. It does not bundle Ollama or an AI model. Excel mode still requires desktop 64-bit Excel. SQLite mode does not.

For development-only builds using the already-installed WebView2 Evergreen runtime, `-AllowInstalledWebView2` omits the Fixed Version runtime. Such a build does **not** meet the no-install client requirement.

The `-IncludePrivateUserDatabase` flag includes `UserData\IMS-Local.db` in the output. It is only for a private deployment/test copy and must never be used for a public source release.

## Test using disposable copies

Do not run first-time writes against the only live workbook/database. Copy both sources, verify the copies and test the copies.

| ID | Test | Expected result |
|---|---|---|
| A01 | Connect a valid workbook copy | Expected sheets, ListObjects and column order validate before edits are enabled |
| A02 | Connect malformed workbook copy | Missing/renamed/reordered schema is rejected with a clear message |
| A03 | Connect a new SQLite file without Excel | Database initializes and adds categories/settings/Walk-in customer |
| A04 | Create first Admin in an empty source | One Admin row, setup marker and audit entry are saved |
| A05 | Connect a second source under the same Windows profile | The same primary Admin can sign in; only a PBKDF2 verifier is mirrored into the new source |
| A06 | Sign into an existing legacy Admin account | The old supported hash verifies; the stored hash upgrades after successful sign-in |
| A07 | Try to create another first-run Admin after setup | Second setup is refused |
| A08 | Five failed sign-in attempts | Further attempts for that username are temporarily throttled in this process |
| A09 | Create ADMIN/MANAGER/STAFF | UI menus and backend actions respect role permissions |
| A10 | Create/edit product and category | IDs, required fields, barcode and category checks are correct |
| A11 | Adjust stock | Products quantity and stock movement ledger update together |
| A12 | Purchase screen default selection | Valid supplier is selected, never the blank `(None)` placeholder |
| A13 | Complete purchase with several lines | Header, details, supplier total, product stock, movements and audit row all save together |
| A14 | Open purchase without a supplier | Clear message; no blank supplier ID or partial write |
| A15 | Sale screen default selection | Walk-in Customer is created if missing and selected, or a valid customer is selected |
| A16 | Complete sale with several cart lines | Header, details, customer total, stock, movements, invoice number and audit row save together |
| A17 | Sale exceeds stock / malformed values | Sale is rejected without partial updates |
| A18 | Purchase with invalid/future date or non-finite quantity/cost | Request is rejected without partial writes |
| A19 | Audit Log screen | Modern screen loads newest-first with text search/export; the legacy form filters, sorts and tolerates empty/error-cell values |
| A20 | Dashboard period and category data | Values reconcile; product-only category labels appear in the category summary; no NaN/infinite values |
| A21 | Staff dashboard and restricted tables | Staff cannot read Admin/audit/settings/cost records; financial dashboard values are masked |
| A22 | Open DataBridge from the dashboard | Sidecar starts locally, loads a sanitized snapshot and can return to IMS |
| A23 | DataBridge AI | With Ollama/model installed, SQL displayed is one allowed SELECT and results match the chosen workspace datasets |
| A24 | DataBridge staged import/export | Master-data mappings validate; protected transaction/security tables remain blocked |
| A25 | Backup | Backup is created in Documents\IMS Backups; restore is tested only to another copy |
| A26 | Close DataBridge / close IMS | Sidecar process is stopped; temporary session snapshot is removed |

## Current verification status

See `QA_REPORT.md`. The preparation host can run Python, Node and SQLite checks. It cannot run WinForms/WebView2, Excel COM or the .NET Windows target, so Windows runtime/transaction/packaged build tests remain required.


## DataBridge sidecar startup diagnostics (rc4)

If the embedded DataBridge does not open, inspect the newest file matching:

```text
%LOCALAPPDATA%\IMS Modern\Logs\DataBridge-startup-*.log
```

The log captures the sidecar's startup stdout/stderr and exit status. Keep the whole `DataBridge` folder beside `IMS.Modern.exe`; copying only `IMS.DataBridge.exe` will break the PyInstaller onedir bundle. Rebuild the complete portable package with `build.ps1` after updating source.
