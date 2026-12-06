# IMS Modern — open-source desktop IMS (source release)

A Windows desktop interface for the Inventory Management System supplied in `Original/IMS.xlsm` and `OriginalVBA/IMS_VBA_Export.zip`. The interface is built with HTML, CSS and JavaScript inside Microsoft Edge WebView2; a C# WinForms host performs all data access and enforces business rules and user permissions.

**Release status: source release / integration candidate (`1.0.0-rc1`). It is not certified production-ready.** The JavaScript syntax was checked, the source workbook's tables/columns were matched to the connector schema, and the package was statically reviewed. A Windows .NET build, WebView2 runtime test, Excel COM integration test, SQLite workflow test, restore test and full role-acceptance test have not been run in this environment. Do not use it as the only copy of important business records until those tests pass.

## What is included

### Main workflows

- First-run setup for the first active administrator; later sign-in for existing users.
- User administration: create/update users, assign `ADMIN`, `MANAGER` or `STAFF`, activate/disable accounts and reset a user's password.
- Products: barcode, category, brand, supplier, purchase/selling price, opening stock, stock limits, unit, expiry, status and description.
- Categories: create, rename, update and safe delete; renaming a category updates the products using its old category label.
- Stock: current stock, low/out-of-stock views, counted-stock adjustments and movement history.
- Sales/POS: customer selection, barcode quick-add, multiple line items, line and invoice discounts, tax settings, stock validation, invoice numbering, stock decrement, customer totals and printable invoices.
- Purchases: supplier selection, multiple items, received stock, purchase history, supplier totals and stock movement records.
- Customers and suppliers: contact records and linked transaction totals.
- Expenses: date, category, description and amount.
- Dashboard: date periods, hourly/daily/monthly trends, sales by category, inventory by category, low stock and recent sales. Staff receives reduced financial information in keeping with the supplied workbook's role rules.
- Reports: daily/weekly/monthly/yearly sales, sales by product/customer, daily/monthly purchases, purchases by supplier, current/low/out-of-stock inventory, stock movement and profit/loss.
- Administration: audit history, store settings, password change, local backups and health checks.
- CSV export of the audit log; printable report and invoice layouts.

Some legacy VBA screens and utility details are not reproduced one-for-one. In particular, the current UI does not provide an in-app restore wizard, push notifications, a multi-computer server mode, or an automatic two-way Excel/SQLite synchronizer. See `docs/FEATURE-MAP.md` and `docs/TEST-PLAN.md`.

## Choose where the data lives

At launch, the app offers two separate modes:

### 1. Connect to an existing Excel workbook

- Select the `.xlsm` workbook you want to use. Start with a **copy** of your original file for testing.
- This mode requires Windows and 64-bit Microsoft Excel installed.
- The host starts a private hidden Excel COM process, opens the selected workbook with Excel macro execution disabled, checks the expected table names and column names, and then reads/writes those table values.
- All modern-app changes are saved to the workbook as each operation is committed.
- **Important:** this release uses its C# data/business layer to update the workbook tables. It does not call or run the old VBA macros/UserForms. The existing VBA code remains in `OriginalVBA/IMS_VBA_Export/` for reference and for continuing to open the workbook in Excel outside the modern app.
- Close IMS Modern before opening the connected workbook in Excel. Do not edit the same workbook in Excel while IMS Modern is connected.
- The source workbook is copied into this package unchanged. It currently contains default categories and settings; the inspected workbook had no populated user, product, supplier, customer, sales, purchase or expense records. Check your own workbook before sharing it.

### 2. Local SQL database (SQLite)

- Choose a new or existing `.db` / `.sqlite` file. The app creates the database structure when it is first opened.
- This works on a PC with no Microsoft Excel installation.
- SQLite is a real local SQL database, but this mode is a **single-computer/local-file** deployment, not a server database. Do not put the active SQLite database on a shared network folder for multiple people to write to.
- Excel and SQLite are independent data sources. Switching to SQLite does not automatically copy records from Excel, and changes made in one source do not synchronize to the other.
- The local SQLite file is not encrypted by this project. Windows file permissions and BitLocker/device encryption should protect the file and its backups.

## Windows requirements and portable run mode

- Windows 10/11 x64.
- .NET 10 SDK is needed only on the machine that builds the release. The published application carries the .NET runtime, so end users do not install .NET.
- WebView2 is required by the embedded interface. A complete portable release bundles Microsoft's x64 Fixed Version runtime beside the app; this avoids a separate WebView2 installation. Microsoft notes that Fixed Version binaries add more than 250 MB, do not auto-update, and must be updated by the app publisher: [runtime distribution](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/distribution).
- Excel mode only: 64-bit Microsoft Excel desktop. A user without Excel can choose SQLite mode.

The project targets .NET 10 LTS; Microsoft's published lifecycle lists support through 14 November 2028: [Microsoft .NET support policy](https://dotnet.microsoft.com/en-us/platform/support/policy).

## Build a portable no-install release on Windows

The source ZIP does not contain Microsoft's large WebView2 runtime binaries. Download the **x64 Fixed Version** `.cab` from the [official Microsoft WebView2 download page](https://developer.microsoft.com/en-us/microsoft-edge/webview2/), then prepare and publish the portable folder:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\scripts\Prepare-WebView2Runtime.ps1 -CabPath "C:\path\to\Microsoft.WebView2.FixedVersionRuntime.x64.cab"
.\build.ps1
```

The build machine needs the .NET 10 SDK and internet access for NuGet restore. The build also copies your supplied workbook to `Workbook\IMS.xlsm` inside the portable folder, so Excel users can select it. Treat each user's workbook copy as that user's own data file; this local app does not synchronize separate copies. It creates:

- `release\IMS-Modern-Portable\` — complete x64 app folder.
- `release\IMS-Modern-Portable-win-x64.zip` — folder ready to share with users.

End users extract the ZIP and double-click `Open IMS.vbs`, `Start IMS.cmd`, or `IMS.Modern.exe`. They do not need .NET, Node.js, Visual Studio, or a separate WebView2 installation. Keep the `WebView2Runtime` folder beside `IMS.Modern.exe`; do not distribute only the executable. The `.NET` and WebView2 runtimes are bundled, not installed system-wide.

For a smaller build that relies on WebView2 already being present on every target computer, run `.\build.ps1 -AllowSystemWebView2` in PowerShell. Prefer the complete Fixed Version package for the no-install requirement. The app also checks for a locally bundled runtime first and falls back to the machine's Evergreen runtime if no bundled runtime exists.

**Do not double-click `src\IMS.Modern\Frontend\index.html` to run the app.** It is only the user-interface resource. Excel/SQLite access and permissions run in the native C# host; opening the HTML alone will not start the database bridge.

For development from source, open `src\IMS.Modern\IMS.Modern.csproj` in a Visual Studio version that supports the .NET 10 SDK, or run:

```powershell
dotnet restore .\src\IMS.Modern\IMS.Modern.csproj
dotnet run --project .\src\IMS.Modern\IMS.Modern.csproj
```

## First-time setup and roles

**Legacy macro warning:** the supplied VBA export contains a `CreateDefaultUsers` routine with example accounts/passwords (`admin/admin123`, `manager/manager123`, `staff/staff123`) and an emergency admin-reset routine. The modern app does not run these macros. Do not run those legacy routines on a live workbook; remove/reset any such accounts before using a workbook that already contains them. The inspected workbook supplied with this package had no user records.


The first successful setup creates one `ADMIN` account in the selected data source. The initial password must be at least 10 characters and satisfy the password policy. There is no built-in default username/password.

- **ADMIN**: full access, user administration, audit, settings, backup management and destructive actions.
- **MANAGER**: day-to-day business management, products, categories, suppliers, purchases, stock, reports, customers, expenses and sales; user administration, audit and settings are hidden.
- **STAFF**: dashboard, product lookup (read-only), sales/POS and customer workflows; restricted from purchase costs, purchases, suppliers, expenses, stock control, reports and administration. Financial dashboard values and charts are reduced.

Authorization is enforced again in C#; hiding a menu item in JavaScript is not the security boundary.

## Data model mapped from your workbook

The connector validates the existing workbook ListObjects and column order for these tables:

| Workbook table | Worksheet | Purpose |
|---|---|---|
| `tblUsers` | Users | Sign-in accounts and roles |
| `tblProducts` | Products | Catalogue, prices, barcode and on-hand stock |
| `tblCategories` | Categories | Product categories |
| `tblSuppliers` | Suppliers | Supplier directory and totals |
| `tblCustomers` | Customers | Customer directory and totals |
| `tblSales` | Sales | Invoice header |
| `tblSaleDetails` | SaleDetails | Invoice lines |
| `tblPurchases` | Purchases | Purchase header |
| `tblPurchaseDetails` | PurchaseDetails | Purchase lines |
| `tblStockMovements` | Inventory | Stock movement ledger |
| `tblExpenses` | Expenses | Operating expenses |
| `tblSettings` | Settings | Shop and numbering settings |
| `tblAuditLog` | AuditLog | Activity history |

## Important operating rules

- Make a separate copy of the workbook/database before first use and before every upgrade.
- In Excel mode, one application owns the workbook at a time. Close Excel windows that have this workbook open before connecting.
- Do not force-close IMS Modern while a save is in progress.
- The Excel connector makes a temporary pre-operation checkpoint before each write batch and attempts a rollback on a failed batch. If rollback cannot be verified, it stops that connection and preserves a recovery copy in the Windows temp folder. Check the error message and restore from a known-good backup before continuing.
- Daily automatic backup runs at sign-in for ADMIN/MANAGER when enabled. Manual backup and backup file listing/deletion are available in Settings for ADMIN.
- Backups are stored under `Documents\IMS Backups`. They contain business data and must be protected like the live database.
- The SQLite schema is separate from the Excel workbook. Keep a backup before switching or changing data sources.

## Security notes

See [`SECURITY.md`](SECURITY.md). In brief: password hashes use PBKDF2-SHA256 with a per-account random salt; the application uses a session timeout, an in-process failed-login throttle, origin checks and a small action bridge; the local database and backups are not encrypted at rest. This is a local desktop app, not an internet-facing service.

## Open source and legacy materials

- New IMS Modern source files are licensed under MIT; see [`LICENSE`](LICENSE).
- The original `IMS.xlsm` and `IMS_VBA_Export.zip` are supplied by the user and are included unchanged for their own compatibility/reference. They are **not** relicensed by this MIT file. Do not publish or redistribute a populated business workbook or its VBA export unless you have checked its rights and removed private records.
- `.gitignore` excludes the supplied `Original/` workbook and `OriginalVBA/` export from Git commits by default. Follow [`docs/PUBLISH-TO-GITHUB.md`](docs/PUBLISH-TO-GITHUB.md) to publish the new source without accidentally adding the legacy files or local business data.

## Project layout

```text
IMS_Modern_Source/
  src/IMS.Modern/        C# host, data stores, security, business rules and web UI
  docs/                  Feature map, architecture, GitHub guide and manual test plan
  Original/              Original supplied workbook (ignored by Git)
  OriginalVBA/           Original VBA export and extracted components (ignored by Git)
  build.ps1              self-contained portable x64 publish script
  Build Portable Release.cmd  one-click build helper for the maintainer
  Start IMS.cmd          click-to-launch script for the built app
  Open IMS.vbs           quiet click-to-launch script for the built app
  PORTABLE-README.txt    end-user run instructions
  scripts/               Fixed Version runtime preparation helper
  SECURITY.md            Security model and limitations
  LICENSE                MIT license for new project files only
  README.md
```
