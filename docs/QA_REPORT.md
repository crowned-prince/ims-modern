# Preparation QA report — 2026-12-06

## Checks completed in the packaging environment

- [x] Opened the supplied `Original/IMS.xlsm` read-only and confirmed 18 worksheet names and 13 Excel ListObjects.
- [x] Parsed all 13 connector table definitions from `ImsSchema.cs` and matched each table name, worksheet, column count, and column order against the supplied workbook. No schema mismatches were found.
- [x] Confirmed the supplied workbook's Users, Products, Suppliers, Customers, Sales, SaleDetails, Purchases, PurchaseDetails, Inventory, Expenses and AuditLog tables contain no business records; Categories has seven records and Settings has 27 records.
- [x] Preserved the supplied workbook byte-for-byte in `Original/IMS.xlsm` and the raw VBA export ZIP byte-for-byte in `OriginalVBA/IMS_VBA_Export.zip`; SHA-256 values match `SHA256SUMS.txt`.
- [x] Preserved the supplied VBA component export; the source ZIP contains 114 entries.
- [x] `node --check src/IMS.Modern/Frontend/app.js` completed without syntax errors.
- [x] Parsed the WinForms project `.csproj` XML successfully.
- [x] Verified the original VBA ZIP with `unzip -t`; no compressed-data errors.
- [x] Checked Git ignore rules for the original workbook, raw VBA ZIP and extracted VBA modules; all are excluded from commits by default.
- [x] Added portable launchers (`Open IMS.vbs`, `Start IMS.cmd`) and a self-contained x64 publishing script.
- [x] Added support for an app-local WebView2 Fixed Version runtime and a preparation script for Microsoft's x64 CAB package.
- [x] Added packaging of the supplied workbook copy as `Workbook\IMS.xlsm` in the portable output.
- [x] Re-ran `node --check src/IMS.Modern/Frontend/app.js`; frontend syntax remains valid.

## Checks not completed

- [ ] C# compilation / NuGet restore — the preparation environment has no .NET SDK/compiler installed.
- [ ] PowerShell execution of the portable build and runtime preparation scripts — PowerShell is not available in this environment.
- [ ] Windows Forms/WebView2 launch — this environment is not Windows and has no WebView2 runtime.
- [ ] Fixed Version runtime extraction and Windows 10 AppContainer ACL launch test — requires Windows and Microsoft's x64 CAB package.
- [ ] Excel COM read/write and rollback test — requires Windows with 64-bit desktop Excel.
- [ ] SQLite workflow integration test using the compiled C# application.
- [ ] Role/security penetration review and full end-to-end acceptance test.
- [ ] Production backup/restore and concurrent-use tests.

This report is a packaging-time record, not a certification. The current downloadable source package contains the launcher/build scripts, not a compiled EXE or the large Microsoft WebView2 runtime CAB. Run `build.ps1` on Windows after preparing the Fixed Version runtime to create the actual no-install end-user ZIP. Complete `docs/TEST-PLAN.md` on Windows before live use.
