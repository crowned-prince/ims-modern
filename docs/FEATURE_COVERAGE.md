# Feature coverage and parity notes

This is a new front end and application layer built around the supplied workbook's schema. It is not a literal conversion of every VBA UserForm and every VBA procedure into web UI. The complete original VBA export is retained in `OriginalVBA/IMS_VBA_Export/` so the existing implementation remains reviewable.

## Current modern application coverage

| Area | Included in this source candidate |
|---|---|
| Data source | Select existing `.xlsm` workbook through Excel COM, or create/open a local SQLite database without Excel |
| First-run access | Create first ADMIN if the chosen data source has no accounts; otherwise sign in with an existing account |
| Authentication | Password policy, PBKDF2-SHA256, compatibility verification for the workbook's legacy 16-hex hash, upgrade legacy hash after successful login, 5 failed attempts / 5-minute process-local lockout, 25-minute idle session |
| Accounts | ADMIN creates and edits accounts, assigns ADMIN/MANAGER/STAFF and enables/disables accounts |
| Product catalogue | Create/update products, category/brand/supplier, barcode, purchase/selling price, min/max stock, unit, expiry date, description and status |
| Categories | Create/update/delete categories, with product category names updated on a rename |
| Stock | Opening stock, controlled adjustments, purchase receipt and sale deduction; stock movement ledger; low/out-of-stock views |
| Purchasing | Supplier-linked purchase entry with purchase lines and stock receipt |
| Sales / POS | Customer selection, cart, discounts/tax, invoice creation, stock deduction, sale history and invoice reprint/print |
| Customers / suppliers | Create/update customer and supplier contacts, protected deletion when linked to history |
| Expenses | Create/update/delete expense entries |
| Dashboard | KPI cards, sales trend, sales by product category, inventory by category, recent sales and low stock; Today, 7 days, 30 days, 90 days, MTD, last month, 12 months, YTD and all-time filters |
| Reports | `SALES_DAY`, `SALES_WEEK`, `SALES_MONTH`, `SALES_YEAR`, `SALES_PRODUCT`, `SALES_CUSTOMER`, `PUR_DAY`, `PUR_MONTH`, `PUR_SUPPLIER`, `INV_CURRENT`, `INV_LOW`, `INV_OUT`, `INV_MOVES`, `FIN_PL` |
| Administration | Settings, password change, audit log, CSV export, manual backup, automatic daily backup and backup list/delete |
| Health | Basic checks for duplicate IDs/usernames/barcodes, negative stock/prices, active admin, and orphan references |

## Role summary

| Capability | ADMIN | MANAGER | STAFF |
|---|:---:|:---:|:---:|
| Dashboard | Yes | Yes | Yes, with restricted financial data |
| Product list | Yes | Yes | Read-only; purchase price hidden |
| Product/category maintenance | Yes | Yes | No |
| Stock adjustment | Yes | Yes | No |
| Sales / POS | Yes | Yes | Yes |
| Customer maintenance | Yes | Yes | Create/update; delete is ADMIN-only |
| Purchases / suppliers / expenses | Yes | Yes | No |
| Reports | Yes | Yes | No |
| User administration | Yes | No | No |
| Audit log / settings / backup administration | Yes | No | No |

Permissions are checked in the C# application layer as well as hidden in the UI. The UI alone is not the security boundary.

## Known gaps versus the original VBA project

These are not represented as completed features in this release candidate:

- The dashboard does not yet reproduce every original dashboard filter. In particular, the original CUSTOM date range and product/category filter controls are not in the modern UI.
- The original health module has broader diagnostics and repair/counter-reset workflows. The modern health check is a smaller, read-only integrity check; it does not auto-repair data.
- Backup folder selection and backup retention/old-backup cleanup policies from the original VBA workflow are not fully reproduced. Modern backups use the user's Documents\IMS Backups folder; ADMIN can delete listed generated backups.
- The original VBA UserForms and macros are preserved but are not invoked from the modern WebView2 interface. Their behavior should not be assumed to be identical to the modern rewrite.
- The provided SQL option is SQLite for one local PC. A shared central SQL Server/PostgreSQL deployment, API service, remote login, multi-device synchronisation and multi-user concurrent network service are not included.
- No verified data migration wizard from Excel to SQLite is included.
- There is no installer, code signing certificate, auto-updater, MFA, remote authentication service, or encrypted SQLite database in this candidate.

Do not use this list as a substitute for the test matrix. Any workflow important to your shop must pass acceptance tests against a working copy of real-shaped data before deployment.
