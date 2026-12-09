# Changelog

## 1.2.0 — Actual IMS database profile and paired-file diagnostics

- Inspected the user-provided macro-enabled IMS Modern workbook and SQLite database read-only.
- Added a 13-table actual schema profile with Excel-to-SQLite mapping, column/type metadata, primary keys, and write policies; no business records or secret values are bundled.
- Added paired workbook/SQLite comparison, including the `tblStockMovements` ↔ `Inventory` mapping, `AuditLog.AuditId` difference, and Settings-key count differences.
- Added SQLite read-only integrity, logical-reference, duplicate, product-value, and stock-ledger checks.
- Kept Users, Settings, and AuditLog record values out of diagnostics and the workspace.
- Added controlled SQLite-to-new-XLSM snapshot planning; protected tables are excluded and the source workbook/database are never overwritten.
- Blocked snapshot generation when SQLite integrity fails or ERROR-level validation findings remain.
- Fixed workbook row totals to include record counts from protected tables without exposing their contents.
- Expanded regression coverage to 36 passing automated tests.

## 1.1.0 — IMS Modern integration

- Added dedicated IMS Modern Integration page for Excel workbook copies and SQL database copies.
- Added a documented 13-table IMS Modern Excel profile.
- Added runtime ListObject/schema inspection; actual column headers come from the selected workbook/database.
- Added conservative semantic field recognition, confidence/reason display and manual one-to-one mapping overrides.
- Added required-field, numeric/date, duplicate-key, selected foreign-reference and SQL NOT NULL preflight validation.
- Added guarded append-only master-data imports for Products, Categories, Suppliers and Customers.
- Blocked bulk imports to Users, Settings, AuditLog and operational transaction/ledger tables.
- Added product stock-ledger protection: non-zero imported stock is rejected and must be initialized through IMS Modern workflows.
- Added Excel COM writer that creates a new workbook copy and disables macros/events while the temporary copy is open.
- Added SQLite consistent snapshot and SQL-transaction append workflow.
- Added integration tests for workbook table inspection and SQLite copy integrity.

## 1.0.0 — Initial DataBridge

- Generic file/database import, data preparation, combine, export and local Ollama analyst.
