# Feature coverage and integration boundaries

## Unified modules

| Module | Included | Notes |
|---|---|---|
| IMS Modern shell | Yes | C# WinForms host + WebView2 frontend |
| Excel data provider | Source implemented | Excel x64 and Windows required; table schema checked; macros disabled |
| SQLite data provider | Source implemented | Local single-PC database; does not require Excel |
| One primary Admin identity | Source implemented | Per Windows user profile; hashed credential mirrored to connected sources |
| Sales/POS | Source implemented | Valid customer, cart, stock, totals, invoice and audit in one batch |
| Purchases | Source implemented | Valid supplier, cart, receipt, supplier total, stock movement and audit in one batch |
| Audit Log | Source implemented | Admin-only modern route; defensive legacy VBA patch supplied |
| Dashboard/graphs | Source implemented | Date ranges, category sales, inventory categories and Staff masking |
| DataBridge | Integrated source | Started from IMS Modern as an in-process-window/local sidecar; not launched manually after a complete build |
| DataBridge import/clean/combine/export | Source included | File/SQL workspace and staged outputs |
| IMS schema mapper | Source included | Auto field suggestions and validation; user reviews mapping before output |
| AI Analyst | Source included | Local Ollama + DuckDB/sqlglot read-only SQL checks; model not included and answers are not guaranteed |

## Data and write boundaries

- The active IMS source is Excel **or** SQLite at a time, not both simultaneously within the IMS transaction service.
- DataBridge receives a sanitized snapshot of selected fields for analysis. It does not receive password hashes, settings or audit rows and cannot directly mutate the live IMS store.
- DataBridge writes staged copies and workspace data. The main IMS app remains responsible for sales, purchase, invoice, stock movement and audit transaction flows.
- There is no background/two-way Excel↔SQLite synchronization or automatic file-format conversion. Use the DataBridge mapping/preflight/export workflow and retain copies.
- Bulk append remains blocked for `Users`, `Settings`, `AuditLog`, `Sales`, `SaleDetails`, `Purchases`, `PurchaseDetails`, `StockMovements`/`Inventory` and `Expenses` where bypassing IMS business rules would be unsafe. Products, Categories, Suppliers and Customers are the approved master-data import targets subject to validation.

## Roles

| Capability | ADMIN | MANAGER | STAFF |
|---|:---:|:---:|:---:|
| Dashboard | Full | Full | Operational, non-financial view |
| Products | Create/update/delete | Create/update | Read-only |
| Categories | Manage | Manage | No |
| Stock adjustments | Yes | Yes | No |
| Sales/POS | Yes | Yes | Yes |
| Purchases/suppliers/expenses | Yes | Yes | No |
| Reports | Yes | Yes | No |
| User administration | Yes | No | No |
| Audit/settings/backup administration | Yes | No | No |

Backend checks are the authorization boundary; hidden frontend controls are not sufficient by themselves.

## Current limitations

- No server edition, remote multi-user service, central identity across Windows computers, MFA or automatic two-way synchronization.
- No SQLite encryption at rest, code signing, auto-updater, installer, or independent penetration test.
- No in-app database restore wizard.
- AI requires local Ollama and an installed model; model output can be incorrect and must be reviewed.
- The source was not compiled or run on Windows in this preparation environment. Excel COM, VBA compile and packaged-sidecar tests remain open acceptance items.
