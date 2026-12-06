## 1.0.0-rc2 — portable launch packaging

- Added click-to-launch scripts for the published app (`Open IMS.vbs` and `Start IMS.cmd`).
- Added app-local WebView2 Fixed Version runtime lookup with fallback to installed Evergreen runtime.
- Added a runtime CAB preparation script and Windows x64 self-contained portable publishing flow.
- Added the supplied workbook copy to portable output for Excel-mode selection.
- Documented that `Frontend/index.html` is a resource and must be hosted by the native app.
- C# build, PowerShell packaging, WebView2 and Excel/SQLite end-to-end checks remain pending on Windows.

# Changelog

## 1.0.0-rc1 — 2026-12-06

- Initial modern WinForms/WebView2 front end and dual data-source source package.
- Added Excel COM and local SQLite stores using the supplied IMS table model.
- Added role-based authentication, user management, catalogue, stock, purchase, sales/POS, invoice, reports, dashboard, audit, settings, backup and CSV export workflows.
- Added source coverage, security, schema and Windows acceptance-test documentation.
- Preserved the supplied workbook and VBA export as original project references.

This is a source release candidate, not a compiled or production-verified installer.
