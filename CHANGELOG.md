# Changelog

## 1.1.0-rc4 — 2026-12-09

- Fixed DataBridge sidecar startup configuration: removed the unsupported `server.portFallback` CLI flag and stopped passing configuration options through Click argument parsing.
- Passed Streamlit server settings through documented `STREAMLIT_*` environment variables and kept the launcher command to `streamlit run app.py`.
- Added captured stdout/stderr and a per-launch diagnostic log under `%LOCALAPPDATA%\IMS Modern\Logs`; startup errors now include the last output lines and log path. Built the helper with a hidden, redirectable console so the C# host can actually collect its output.
- Increased the sidecar health-startup window to 60 seconds and added regression tests for the launcher and host configuration contract.


## 1.1.0-rc3 — 2026-12-08

- Fixed Audit Log navigation, newest-first ordering, search and CSV export in the modern interface; hardened legacy Audit Log cell/date handling.
- Fixed sale and purchase party preselection so the cart is not confused with the customer/supplier selection; skip the legacy blank `(None)` supplier placeholder.
- Added strict numeric/date checks and all-or-nothing transaction batches for modern sales and purchases.
- Added finite-safe dashboard aggregation and frontend chart normalization to prevent NaN/infinite graph values.
- Expanded the unified regression suite to 11 passing source-level checks; updated QA documentation with explicit Windows/runtime limitations.

## 1.1.0-rc2 — 2026-12-08

- Combined IMS Modern and DataBridge 1.2 into one Windows desktop host. DataBridge is started as a loopback-only sidecar and shown inside the same WebView2 window.
- Added a short-lived, ticketed and sanitized snapshot handoff from the active IMS source to DataBridge; live database credentials, user hashes, audit rows and customer/supplier contact fields are excluded.
- Added one primary Admin identity per Windows user profile, with PBKDF2 verifiers mirrored to each connected source; no plaintext password is copied between data stores.
- Fixed modern sales/purchase party validation and made save batches include transaction rows, stock movements, totals and audit rows together.
- Tightened transaction numeric/date validation, improved product-category graph coverage and masked dashboard finance data for Staff.
- Added legacy VBA form/module patches for Walk-in Customer selection, blank supplier placeholder handling and defensive Audit Log filtering.
- Updated Windows portable build, runtime preparation, security, VBA patch and acceptance-test documentation.

## 1.0.0-rc1 — 2026-12-06

- Initial modern WinForms/WebView2 interface and dual Excel/SQLite data-source source package.
- Added initial Excel COM and local SQLite providers, role-based authentication, stock, purchasing, sales/POS, reports, dashboard, audit, settings and backup workflows.

This remains a source release candidate. It has not been built or tested on Windows in the current preparation environment.
