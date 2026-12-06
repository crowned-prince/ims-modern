# Build, run and acceptance test guide

## Requirements

- Windows 10/11, x64
- .NET 10 SDK and PowerShell 5.1+ on the BUILD machine only
- Microsoft WebView2 x64 Fixed Version CAB on the BUILD machine for a complete portable package
- Microsoft Excel desktop x64 only for Excel mode

The published app is self-contained for .NET. A complete portable release places the WebView2 Fixed Version runtime beside the app so client machines do not need a separate runtime installation. Fixed Version is a large package (over 250 MB) and does not auto-update; publisher must periodically rebuild with a patched version.

## Build a complete portable release on Windows

1. Download the x64 Fixed Version `.cab` from Microsoft's [official WebView2 download page](https://developer.microsoft.com/en-us/microsoft-edge/webview2/).
2. Extract the source project to a local directory (not a network share).
3. Open PowerShell in the project root and run:

   ```powershell
   Set-ExecutionPolicy -Scope Process Bypass
   .\scripts\Prepare-WebView2Runtime.ps1 -CabPath "C:\path\to\Microsoft.WebView2.FixedVersionRuntime.x64.cab"
   .\build.ps1
   ```

4. The complete portable folder and ZIP are created under `release\`. The build includes the supplied workbook copy at `Workbook\IMS.xlsm`.
5. On a client computer, extract the complete ZIP and double-click `Open IMS.vbs`, `Start IMS.cmd`, or `IMS.Modern.exe`. Do not separate the `WebView2Runtime` folder from the executable.
6. Users do not install .NET, Node.js, Visual Studio, or WebView2. Excel mode still requires 64-bit Microsoft Excel; SQLite mode does not.

For test/development on a computer that already has WebView2, `.\build.ps1 -AllowSystemWebView2` creates a smaller package that does not include the runtime and therefore does not meet the full no-install requirement.

**Do not open `Frontend\index.html` directly.** It is loaded by the native host and has no direct Excel/SQLite bridge when opened as a standalone file.

You can also open `src\IMS.Modern\IMS.Modern.csproj` in Visual Studio with the .NET desktop development workload installed and publish for `win-x64`.

## Initial run with Excel

1. Close `IMS.xlsm` in other Excel windows.
2. Copy `Original\IMS.xlsm` to a test folder such as `C:\IMS-Test\IMS-Test.xlsm`.
3. Start IMS Modern and choose **Connect to Excel workbook**.
4. Select the test copy, not your master workbook.
5. If no accounts exist, create an administrator. Otherwise use a test account already in the workbook.
6. Add a test category/product, adjust stock, create a test purchase, make a test sale and print/re-open its invoice.
7. Check that the correct workbook tables changed and that the original workbook outside the test folder did not.

## Initial run with SQLite

1. Start IMS Modern and choose **Use a local database**.
2. Create a new test file such as `C:\IMS-Test\IMS-Test.db`.
3. Create the first administrator.
4. Repeat product, stock, purchase, sale, report, backup and restore tests.
5. Confirm that this mode works on a Windows PC where Excel is not installed.

## Acceptance test matrix

Run all tests on a backup/copy and record pass/fail, app version, Windows build, Excel build (if used) and the test data set.

| ID | Test | Expected result |
|---|---|---|
| A01 | Connect a valid supplied workbook | All expected sheets/tables/columns validate; login/setup screen appears |
| A02 | Connect a workbook with renamed/missing table or reordered columns | Connection fails before data is edited, with a useful schema error |
| A03 | Connect SQLite without Excel installed | Local DB opens and seeds categories/settings/walk-in customer |
| A04 | First-run setup on empty data source | One active ADMIN is created; setup marker and audit entry are written |
| A05 | Repeat first-run setup after completion | Second administrator setup is refused |
| A06 | Five wrong passwords | Account sign-in is temporarily throttled for that username in this process |
| A07 | Create ADMIN/MANAGER/STAFF accounts | Each role sees only its permitted sections and server-side actions are refused outside its role |
| A08 | Legacy hash login (on a test account only) | Legacy password verifies, then hash is upgraded to PBKDF2-SHA256 |
| A09 | Create/edit product and category | IDs assigned; barcode/category checks work; category rename updates linked product category values |
| A10 | Adjust stock | Product quantity changes and stock movement is recorded with actor/reference |
| A11 | Complete purchase | Purchase header/lines are saved and product stock increases; supplier totals update as designed |
| A12 | Complete sale | Sale header/lines saved; stock decreases; customer totals and invoice number update |
| A13 | Attempt sale exceeding available stock | Sale is rejected without partial transaction data or partial stock deduction |
| A14 | Print/reopen invoice | Persisted invoice header, lines and shop settings are displayed correctly |
| A15 | Low/out-of-stock and category dashboard | Counts and category summaries match the source data for the selected date period |
| A16 | Run all 14 report keys | Each report returns expected rows/totals for the chosen test dates |
| A17 | Staff tries to read restricted costs/admin data | Backend denies restricted tables and omits purchase cost fields |
| A18 | Export text beginning with `=`, `+`, `-`, `@` | CSV output neutralises formula-like text |
| A19 | Manual and daily backup | Backup appears in Documents\IMS Backups and can be opened/restored as a copy |
| A20 | Induce a controlled Excel write failure in a disposable copy | The pre-operation checkpoint is restored or the connection is faulted with recovery path displayed |
| A21 | Idle for 25 minutes | Session expires and protected actions require sign-in again |
| A22 | No Excel installed | SQLite option still functions; Excel option explains Excel requirement |

Do not induce an Excel failure in the only copy of your workbook.

## Restore check

For Excel mode, copy a backup `.xlsm` to a separate folder and open it in Excel. For SQLite mode, close the application, copy a backup `.db` to a new filename, connect to that copy, and confirm the expected test records exist. Never overwrite your only live database while testing restore.

## Build validation status in this delivery

The JavaScript file was checked with Node's syntax checker. The C# application could not be compiled or launched in the Linux build environment used to prepare this source package because the Windows desktop toolchain, Windows Excel COM automation and WebView2 runtime are not available there. Run the full Windows acceptance matrix above before operational deployment.
