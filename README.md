# IMS Unified — Modern IMS + DataBridge

**Release:** `1.1.0-rc4` (source release candidate)  
**Platform:** Windows 10/11 x64  
**Purpose:** one desktop application for IMS operations, data preparation, comparison, import/export and local AI-assisted analysis.

> **Release status:** this is an integration/source candidate, not a certified production release. JavaScript and Python source checks and the available DataBridge tests have been run. This Linux preparation environment has no Windows/.NET compiler, Excel COM or WebView2 runtime, so the native application has not been compiled or end-to-end tested here. Do not use it as the only copy of important business data until the Windows acceptance tests pass.

## What is combined

The unified desktop shell contains two cooperating parts:

1. **IMS Modern** — a C# WinForms host with a local HTML/CSS/JavaScript interface, server-side business rules and Excel/SQLite data providers.
2. **IMS DataBridge 1.2** — the existing local data-preparation workspace (Streamlit/Python), packaged as a sidecar and opened inside the same WebView2 window. It supports file/database import, profiling, cleaning, joins/appends, schema mapping, staged exports and read-only AI analysis.

The DataBridge module is no longer a separate user-facing application to launch manually after a proper Windows build. IMS Modern starts it and supplies a temporary, sanitized snapshot of the currently connected IMS data. The sidecar is bound to loopback and is stopped when the user returns to IMS.

## Main IMS workflows

- First administrator setup and sign-in; user administration with `ADMIN`, `MANAGER` and `STAFF` roles.
- Product and category catalogue, barcode lookup, stock adjustment, low-stock and stock-movement history.
- Sales/POS with selected customer, cart lines, validation, invoice numbering, stock deduction, customer totals and invoice print/re-open.
- Purchases with selected supplier, cart lines, validation, stock receipt, supplier totals and stock movement ledger.
- Customers, suppliers, expenses, reports, dashboard charts, settings, backups, health checks and audit history.
- Audit Log is available from the Admin navigation. The separate legacy VBA patch also hardens the old Audit Log form.
- Sales and purchase writes validate the selected party independently from cart contents, reject invalid/non-finite values and commit the invoice/purchase plus stock and audit changes as one store batch.
- Dashboard category summaries also include category labels found on products if an older workbook has an orphan category label. Staff dashboard financial totals and charts are masked/restricted.

## Data sources and the Admin account

### Excel workbook

- Connect to an existing macro-enabled `.xlsm` workbook copy. The modern Excel connector intentionally requires the workbook tables and keeps the VBA project in the `.xlsm` file.
- Requires Windows and **64-bit desktop Microsoft Excel**. The connector uses a private hidden Excel automation instance, validates the expected table schema and disables macro execution.
- The C# business layer edits workbook tables; it does **not** invoke the old VBA macros/UserForms. A separate patch bundle is provided for people who still open the original workbook in Excel.
- Close the connected workbook in other Excel windows while IMS owns it.

### SQLite database

- Connect to an existing `.db`/`.sqlite` file or create a new local database.
- Does not require Excel. This is a single-computer local-file mode, not a multi-PC server database.

### Switching and combining

Excel and SQLite are selectable data sources; the main IMS application connects to one source at a time. It does not continuously synchronize the two or silently convert file formats. Use DataBridge to inspect/compare a workbook and SQLite file, map fields, validate imports and export staged copies. Transaction tables (sales, purchases, sale lines, purchase lines, stock movements and audit records) must be created by IMS transaction workflows, not bulk-imported around the business rules.

When DataBridge is opened from IMS Modern, it receives a **sanitized, read-only snapshot** of approved business fields from the active data source. It does not receive password hashes, settings, audit log rows or customer/supplier contact details, and it does not get a live database connection or Excel COM object. DataBridge edits its workspace and creates reviewed output copies; it does not write those changes directly back to the live IMS database.

### One primary Admin login

The primary `ADMIN` credential is maintained in a small identity database under the current Windows user's `%LOCALAPPDATA%` profile. That same Admin username/password can be used with Excel and SQLite data sources opened by that Windows profile. A PBKDF2-HMAC-SHA256 verifier (salted password hash) is mirrored into each connected source's `Users` table; the plaintext password is not copied into those business databases. A source that was disconnected receives the current verifier the next time it is connected. This is **not** a cloud or cross-PC identity server. Other staff/manager accounts remain specific to their data source.

If the first source already has an active legacy Admin, the app adopts that account's existing hash; it does not invent or reveal a default password. Sign in with the existing credential and the old supported 16-hex hash is upgraded after successful verification. If the same Admin username is already assigned to a non-Admin account in another database, the app stops and asks for that conflict to be resolved rather than silently changing the account's role.

## DataBridge and local AI

DataBridge supports CSV, TXT, XLSX, XLSM, XLS, JSON, Parquet and SQLAlchemy database connections. It can inspect columns and data quality, clean/convert fields, append or join datasets, validate IMS master-data mappings, and export staged Excel/CSV/SQL outputs.

The AI Analyst uses a local **Ollama** service at `http://localhost:11434`; no hosted AI API key is used by this configuration. Install Ollama and download a compatible model separately. The AI generates one read-only `SELECT`, which is checked with DuckDB/sqlglot and executed against the in-memory workspace. It cannot guarantee that model explanations are always correct. Check the displayed SQL and returned data before acting on any recommendation. Accuracy and speed depend on the selected model and your PC.

## Build a portable Windows release

This repository contains source and build scripts; it does **not** contain a precompiled `IMS.Modern.exe`, the full packaged Python sidecar, or the large Microsoft WebView2 Fixed Version runtime. A Windows build computer needs:

- Windows 10/11 x64 and PowerShell 5.1+.
- .NET 10 SDK.
- Python 3.11 x64 via the `py` launcher (for the build only).
- Internet access to restore NuGet/Python packages during the build.
- The x64 WebView2 Fixed Version runtime CAB downloaded from Microsoft's official WebView2 page.
- 64-bit Microsoft Excel only if the resulting app will use Excel mode.

On the Windows build computer:

1. Extract the source ZIP to a normal local folder.
2. Optionally copy your private starter workbook to `Original\IMS.xlsm`. It is not included in the public source ZIP.
3. Download the x64 WebView2 Fixed Version CAB, then prepare the local runtime:

   ```powershell
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
   .\scripts\Prepare-WebView2Runtime.ps1 -CabPath "C:\Downloads\Microsoft.WebView2.FixedVersionRuntime.x64.cab"
   ```

4. Run the full build:

   ```powershell
   .\build.ps1
   ```

5. The portable output is created at `release\IMS-Unified-Portable-win-x64.zip`.

End users extract that ZIP and double-click `Open IMS.vbs` or `Start IMS.cmd`. The complete compiled portable package is designed not to require separate .NET, Python, Node.js or WebView2 installation on the end-user PC. Keep the entire extracted folder together. **Do not open `Frontend\index.html` directly.** AI still requires Ollama and a model installed separately. Excel mode still requires 64-bit Excel.

The `-IncludePrivateUserDatabase` switch exists only for a private test/deployment bundle. It copies `UserData\IMS-Local.db` into the portable output. Never use that switch for a public GitHub release or a ZIP shared with other people.

## VBA patches for the original Excel forms

`PatchedVBA\` contains updated `frmSales`, `frmPurchase`, `frmAuditLog`, `modCustomers` and `modAudit` source plus the matching `.frx` form resource files. They address the blank supplier placeholder selection, ensure a Walk-in Customer exists for sales, and make Audit Log reads tolerate blank/error cells. See [`docs/VBA-PATCH-INSTALL.md`](docs/VBA-PATCH-INSTALL.md).

These patches are separate from the C# desktop app. Apply them only to a backup copy of your `.xlsm`, then run Debug → Compile VBAProject and test it before using the workbook for real transactions.

## Checks and limitations

Latest checks recorded in [`docs/QA_REPORT.md`](docs/QA_REPORT.md):

- Unified static regression suite: 11 tests passed.
- DataBridge Python suite: 46 tests discovered, 42 passed; four AI safety tests were skipped because `duckdb` and `sqlglot` are not installed in this offline preparation environment.
- The attempt to install those missing packages could not reach the package index from this environment. The Windows builder installs all dependencies from `DataBridge\requirements.txt`.
- JavaScript syntax check, Python source compilation, project XML parsing, workbook schema comparison, SQLite integrity check and archive integrity checks were performed.
- The Windows C# build, WebView2 runtime, Excel COM read/write/rollback, packaged sidecar startup, actual dashboard/transaction UI and full Windows acceptance matrix are **not verified here**. The rc4 sidecar launcher now uses Streamlit environment configuration and records stdout/stderr to `%LOCALAPPDATA%\IMS Modern\Logs\DataBridge-startup-*.log` to make Windows startup failures diagnosable.

Other limitations: no automatic Excel/SQLite synchronization, no remote multi-user server, no SQLite encryption at rest, no code signing, no auto-updater, no in-app backup restore wizard, and no independent penetration test. Do not treat this source candidate as error-free or certified production software until the missing acceptance tests are completed.

## Repository contents

```text
src/IMS.Modern/     C# desktop host, data providers, security, service layer and frontend
DataBridge/         Integrated DataBridge 1.2 source, tests and schema profile
PatchedVBA/         Separate fixes for the legacy Excel UserForms/modules
docs/               Architecture, data model, acceptance plan, QA and release guides
Original/           Optional private workbook input (excluded from public source ZIP)
OriginalVBA/        Optional private legacy export (excluded from public source ZIP)
UserData/            Private SQLite input (excluded from source ZIP and Git)
build.ps1            Unified Windows portable build
```

## License

New IMS Unified/IMS Modern/IMS DataBridge integration source is covered by the included MIT license, subject to the original DataBridge license/third-party notices. User-supplied workbook/VBA files are excluded from the public source release and are not relicensed by this project.
