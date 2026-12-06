# Feature map against the supplied IMS VBA project

This map distinguishes existing features in the user's workbook/export from what the current modern source release implements.

| Existing area in the supplied project | Modern source release |
|---|---|
| Login and initial administrator setup | Included; first admin is created per data source |
| User accounts and roles | Included; ADMIN / MANAGER / STAFF; no delete-user action, disable instead |
| Products and barcode fields | Included; create/edit and safe admin-only delete; staff read-only |
| Categories | Included; create/rename/edit/safe delete |
| Suppliers | Included; contacts and purchase relationship summaries |
| Customers | Included; contacts, total spend, built-in walk-in customer protection |
| Sales and invoice details | Included; POS transaction, line/invoice discount, tax, stock validation, detail rows and printable invoice |
| Barcode scanning in sales | Included; scanner input matches an active product's barcode and adds one unit |
| Purchases and purchase details | Included; receive items, update stock and supplier totals |
| Inventory/stock movement | Included; opening stock, purchases, sales and counted-stock adjustments are logged |
| Expenses | Included |
| Dashboard | Included; period selector, hourly/daily/monthly trend, summary cards, low stock and recent sales |
| Category dashboard | Included; inventory value/units and sales by category (financial portions hidden from Staff) |
| Charts | Included as modern in-page graphs; staff does not see financial chart data |
| Reports | Included for the report keys: SALES_DAY, SALES_WEEK, SALES_MONTH, SALES_YEAR, SALES_PRODUCT, SALES_CUSTOMER, PUR_DAY, PUR_MONTH, PUR_SUPPLIER, INV_CURRENT, INV_LOW, INV_OUT, INV_MOVES and FIN_PL |
| Audit log | Included; administrator-only access |
| Settings | Included for admin store identity, phone/address, currency, tax, auto backup and invoice footer |
| Password change | Included for current signed-in user |
| Backup | Included; manual backup, backup list/delete, automatic daily backup for ADMIN/MANAGER when enabled |
| Backup restore | No in-app restore wizard. Close the app and restore a verified backup file manually; test this first on a copy |
| Health checks | Included; current validation checks should be reviewed against the original `frmHealth` test list |
| Low-stock alert form/module | Low/out-of-stock views and dashboard indicators included; no Windows push notifications |
| Legacy VBA macros and UserForms | Preserved in `OriginalVBA/IMS_VBA_Export/`; not run inside the modern interface |
| Automatic Excel ↔ SQLite migration/sync | Not included; the two data sources are independent |
| Multi-PC/server mode | Not included; SQLite is local-file/single-computer mode |
| Full 1:1 VBA parity | Not claimed; test each critical workflow using `TEST-PLAN.md` and compare with the legacy workbook before rollout |

## Differences requiring business-owner review

- Modern app does not run the original `modSales`, `modInventory`, `modReports` or other VBA macros. It implements its own C# logic against the same workbook tables. Compare all calculations, invoice numbering, status conventions, tax handling and stock movements against the VBA behavior using copies of your data.
- SQLite is its own schema/data store. No import/export wizard between the workbook and SQLite is included.
- Staff and manager navigation is conservative. User administration and audit are admin-only; Staff is restricted from business-cost and stock-management areas.
- A product with sales, purchase or stock movement history cannot be deleted; mark it Inactive instead.
