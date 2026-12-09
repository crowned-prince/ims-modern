# IMS Modern integration specification

**DataBridge version:** 1.2.0  
**Target:** the public `crowned-prince/ims-modern` v1.0.0 release/source project  
**Integration style:** runtime schema discovery; user-approved mappings; append-only copy workflows

## 1. Source evidence and actual-data boundary

The public IMS Modern README describes a Windows desktop host built with C# WinForms/WebView2. It offers two distinct data modes: an existing `.xlsm` workbook connected through Excel COM, or a local SQLite database. The README lists 13 Excel ListObject names and explicitly states that Excel and SQLite are independent stores without automatic synchronization.

The public README also says the inspected source workbook had default categories/settings but no populated user, product, supplier, customer, sales, purchase or expense records. It warns users to test copies and does not claim production certification. Consequently, this integration does **not** embed or pretend to know the user's private, populated schema/data. It discovers the selected local copy's headers and SQL metadata at runtime.

## 2. Documented Excel table profile

| Named table | Worksheet | Policy | Reason |
|---|---|---|---|
| `tblUsers` | Users | Blocked | Credentials and roles |
| `tblProducts` | Products | Master import | Product catalogue |
| `tblCategories` | Categories | Master import | Product categories |
| `tblSuppliers` | Suppliers | Master import | Supplier directory |
| `tblCustomers` | Customers | Master import | Customer directory |
| `tblSales` | Sales | Read/export only | Invoice headers |
| `tblSaleDetails` | SaleDetails | Read/export only | Invoice lines |
| `tblPurchases` | Purchases | Read/export only | Purchase headers |
| `tblPurchaseDetails` | PurchaseDetails | Read/export only | Purchase lines |
| `tblStockMovements` | Inventory | Read/export only | Stock ledger |
| `tblExpenses` | Expenses | Read/export only | Operating expenses |
| `tblSettings` | Settings | Blocked | Store/system settings |
| `tblAuditLog` | AuditLog | Blocked | Security/audit history |

Actual ListObject headers are read from the workbook using openpyxl for inspection. The writer uses Excel COM against the uploaded bytes saved to a temporary file, with VBA automation security forced off and events disabled. It appends rows only to the chosen copy and saves a distinct output file.

## 3. Field matching

The matcher uses:

1. Exact normalized header equality.
2. Context-aware semantic aliases (for example, `Item Name` → `ProductName` in a Products table; `Vendor ID` → `SupplierID` in a Suppliers context).
3. Conservative high-similarity header matching.

Mappings are one-to-one. Close competing matches are left unmapped instead of guessing. Every suggestion exposes its confidence and reason, and the user can change the destination column in the data editor. The validator checks that one destination column is not assigned twice.

## 4. Validation before write

Current checks include:

- Required entity name mapping and nonblank values for Products, Categories, Suppliers and Customers.
- Numeric parsing and nonnegative constraints for price, quantity, stock and total-like fields.
- Date parsing for recognized date columns.
- Duplicate primary IDs, product barcodes and category names inside the incoming data and against the visible target table.
- Product category/supplier references when the corresponding lookup table is present in the selected copy.
- SQL `NOT NULL` columns that have no default and are not primary keys.
- Empty incoming datasets and unknown/non-importable target tables.

A validation pass is a preflight, not a proof of complete business correctness. Excel formulas, VBA behavior, C# business rules, all database constraints and full operational workflows still require acceptance testing on a disposable copy.

## 5. Why transaction tables are not bulk-importable

IMS Modern's documented business flows coordinate related records. A successful sale writes invoice header and lines, changes product stock, creates a stock movement, updates customer totals and logs audit activity. Purchases coordinate supplier totals, stock and movement records. An external table insert would not invoke those same C# workflows. DataBridge therefore leaves operational transaction tables read/export-only.

Likewise, Users, Settings and AuditLog are blocked to avoid bypassing account/role handling, corrupting store/invoice settings, or creating misleading audit history.

For products, direct import rejects nonzero current/opening stock. Create the product with zero stock, then use IMS Modern's receiving/stock-adjustment workflow to establish stock and movement records. The DataBridge activity log records its own operation; it does not write a native IMS AuditLog record.

## 6. Workbook output

- Original uploaded bytes are preserved.
- A temporary working copy is opened by a hidden Excel process.
- Excel macros and workbook events are disabled before opening.
- The selected target ListObject receives appended mapped values only. Text values beginning with spreadsheet formula characters are written as literal text, not formulas.
- The new workbook is saved with the same `.xlsm` or `.xlsx` extension.
- If Excel COM is unavailable, the app shows a setup error. Direct ListObject import requires Windows, desktop Excel and `pywin32`.

## 7. SQL output

SQL tables are reflected at runtime. The user selects a table that matches a documented IMS entity. Only master entities are importable. Inserts include mapped target columns only and execute in a transaction; no `DROP`, `DELETE`, `UPDATE` or table replacement is issued by this path.

For SQLite, the app uses SQLite's online backup API to produce a new database copy before writing. For remote SQL engines, automatic cloning is not attempted; the user must explicitly confirm that the selected database is a staging/test clone. Database-level foreign-key, unique and type constraints remain authoritative.

The duplicate scan for SQL is limited to the table preview size configured in the app (250,000 rows); a warning is shown at that limit. Databases larger than the preview need a full key check by the operator before import.

## 8. Verification performed for this release

Automated tests cover the 13-table profile, import policy, alias-based column matching, ambiguous-match abstention, missing/invalid/duplicate value detection, stock-ledger protection, named Excel table inspection, SQLite backup-copy creation and append behavior. The test suite also retains the generic transform/export tests.

The build environment used for this release did not have Streamlit, Windows desktop Excel or Excel COM, so the complete UI, `.xlsm` COM write, VBA-preservation behavior and real IMS workbook acceptance workflow were not executed here. Those checks must be run on Windows with a disposable populated workbook/database before production use.


## 9. Paired-file diagnostics and actual uploaded schema

Version 1.2.0 was checked against the user-provided `IMS(1).xlsm` and `IMS-Local.db` copies on 8 December 2026. The workbook has 13 named tables; the SQLite file has 13 application tables and 44 total rows. All 13 table pairs are recognized. Twelve have matching column sets; `AuditLog` has a SQLite-only `AuditId` integer primary key. The workbook's `tblStockMovements` maps to the SQLite `Inventory` table. The Settings structures match but the SQLite copy has two more keys; Settings values are never copied or displayed in diagnostics.

SQLite integrity check passed. The schema declares no SQL foreign keys, so DataBridge separately verifies the known IMS references. The inspected product's current stock agrees with the latest Inventory movement. No ERROR-level relationship or stock-ledger finding was reported.

See [`ACTUAL_DATABASE_AUDIT.md`](ACTUAL_DATABASE_AUDIT.md) for schema compatibility and migration boundaries, and [`../profiles/ims_modern_v1.0_actual_schema.json`](../profiles/ims_modern_v1.0_actual_schema.json) for schema-only mapping metadata. The release source bundle excludes the private user workbook and SQLite file.

The paired-file tab can build a one-way business-data copy from SQLite into a new workbook. Selected business ListObjects are replaced, not appended. Users, Settings and AuditLog remain unchanged from the workbook. Consequently, this output is **not a full Excel-mode database clone**; keep IMS Modern using SQLite as the source of truth unless a separate system-table migration is planned and verified. Export is blocked when integrity or ERROR-level validation checks fail, and SQLite is never updated. The operation requires Windows, desktop Microsoft Excel and `pywin32`; it was not possible to execute Excel COM in the build environment.
