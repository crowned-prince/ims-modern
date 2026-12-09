# IMS Unified QA report — 2026-12-09

## Source and data checks performed

- [x] Read the supplied IMS DataBridge README and integrated the existing DataBridge 1.2 source package into the unified desktop solution.
- [x] Verified the actual SQLite file's `PRAGMA integrity_check` result is `ok` before using it as the private test input.
- [x] Compared the 13 named Excel tables and their headers/order with the connector schema profile.
- [x] Confirmed the unified public source archive can exclude the user-supplied workbook, original VBA export and private SQLite database.
- [x] Inspected the original VBA: purchase supplier list starts with a blank-ID `(None)` row; the previous startup code left the combo at `ListIndex = -1`. Added a helper to choose the first real supplier.
- [x] Added an idempotent non-interactive Walk-in Customer bootstrap and a valid-customer fallback to the legacy sales form.
- [x] Hardened legacy Audit Log text/date conversion against Excel Error, Null and Empty cell values.
- [x] Added strict parsing for modern sale/purchase numeric values and purchase date before writes; added finite-total checks.
- [x] Added category graph labels referenced by products but missing from the categories table.
- [x] Masked Staff dashboard revenue/profit/purchase/cost metrics in the service response and front end.
- [x] Added a VBA patch install guide and a Windows acceptance-test matrix.
- [x] Modern Audit Log now sorts by date/time newest-first and includes working text search and CSV export.
- [x] Dashboard chart aggregates guard against non-finite products, sums and differences; the frontend normalizes non-finite chart values before rendering.
- [x] Shared primary Admin identity stores a PBKDF2 verifier in the Windows user profile and mirrors only the hash into connected data sources; it does not copy plaintext passwords.
- [x] DataBridge opens inside the IMS host and receives a time-limited, allowlisted business-data snapshot; it does not get user password hashes, settings or audit data.
- [x] Fixed sidecar launch configuration by removing the `server.portFallback` CLI option, passing Streamlit settings through documented environment variables, and invoking the app entrypoint without CLI config flags.
- [x] Added sidecar stdout/stderr capture, a per-launch startup log and extended readiness timeout; changed the PyInstaller sidecar to retain standard streams for parent-process capture.

## Automated tests/checks

- [x] Unified source-level regression suite: 11 passed before rc4; the additional DataBridge startup contract suite: 5 passed (16 total source-level tests).
- [x] DataBridge unit tests: 46 tests discovered; 42 passed.
- [ ] Four AI SQL-safety tests were skipped because `duckdb` and `sqlglot` are not installed in this offline environment. Attempted dependency installation could not reach the configured package index; the Windows build process installs the declared requirements.
- [x] `node --check` on the frontend JavaScript.
- [x] Python source compilation for DataBridge and its tests.
- [x] XML parsing of the WinForms `.csproj`.
- [x] SQLite database integrity check on the supplied test copy.
- [x] ZIP integrity checks for the original DataBridge and VBA archive inputs.
- [x] Source-level regression assertions for sales/purchase default selection, modern and legacy audit behavior, strict transaction inputs, shared Admin identity, dashboard masking, SQL read-only gate and safe table allowlist.
- [x] Sidecar-launch contract tests confirm the launcher invokes `streamlit run <app.py>` with no Click config flags, host configuration is passed as environment variables, and output capture is enabled.

## Not completed in this environment

- [ ] C# compilation and NuGet restore — no .NET SDK/compiler is installed in this environment.
- [ ] WinForms/WebView2 startup and navigation — no Windows desktop runtime is available here.
- [ ] PyInstaller packaging and local sidecar startup on Windows; the rc4 launcher fix is source-tested, but a Windows build is still required to verify the frozen process in the user environment.
- [ ] Excel COM read/write, workbook save, rollback and patched VBA form compile — require Windows with 64-bit desktop Excel.
- [ ] Full end-to-end sale/purchase/audit/admin-switch/graph acceptance test on both actual providers.
- [ ] Backup restore, concurrent-use and independent penetration tests.

## Release conclusion

This package is a reviewed **source release candidate**, not a compiled Windows application and not a zero-error or production certification. The legacy form fixes are source patches and still need import/compile/test in Excel. Run `docs/BUILD_AND_TEST.md` on Windows using copies of the workbook/database before using this software for live business transactions.
