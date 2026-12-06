# Manual acceptance and safety test plan

**Run these tests on disposable copies and dummy records only.** Never start by testing on the sole live workbook/database. Record a pass/fail result and keep a backup before each destructive test.

## Build and startup

- [ ] On Windows 10/11 x64, install .NET 10 SDK and WebView2 Evergreen Runtime.
- [ ] Run `build.ps1`; confirm `publish\win-x64\IMS.Modern.exe` and the `Frontend` folder exist.
- [ ] Run on a PC without Excel; select SQLite; confirm a database can be created and initial categories/settings/customer appear.
- [ ] Run on a PC with 64-bit Excel; select a copy of `IMS.xlsm`; confirm schema validation succeeds.
- [ ] Deliberately select a workbook with a renamed/missing table or changed column; confirm connection is rejected before records are changed.
- [ ] Keep the workbook closed in desktop Excel while connected; verify it can be opened in Excel after closing IMS Modern.

## Authentication and permissions

- [ ] First run requires creation of the first admin; confirm no default credentials work.
- [ ] Try a weak/common password and a password containing the username; confirm setup rejects it.
- [ ] Confirm login succeeds for active user and fails for wrong password/disabled user.
- [ ] Confirm five failed attempts trigger temporary lockout; restart app and verify lockout reset behavior is documented.
- [ ] Confirm idle session expires after 25 minutes.
- [ ] Confirm Users and Audit pages are ADMIN-only; managers cannot open them by direct UI action; Staff cannot open restricted routes.
- [ ] Confirm backend authorization rejects a direct attempt to call a restricted action, even if the UI is manipulated.
- [ ] Confirm password hashes never appear in Users lists, logs or frontend messages.
- [ ] Confirm an administrator cannot disable/demote themselves if doing so would remove the last active admin.

## Catalogue and master data

- [ ] Create/edit/search a category; rename one and verify linked product category labels update.
- [ ] Create/edit a product with barcode, category, supplier, cost, selling price, stock limits, expiry and status.
- [ ] Confirm duplicate product barcodes are rejected.
- [ ] Confirm Staff sees products read-only and cannot see purchase cost.
- [ ] Confirm only Admin can delete products and delete is blocked once the product has sale/purchase/stock-movement history.
- [ ] Create/edit customer and supplier records; confirm walk-in customer cannot be changed/deleted.
- [ ] Confirm records linked to transactions cannot be deleted.

## Sales and purchases

- [ ] Create a multi-line sale; include a barcode scanner test, a line discount and an invoice discount.
- [ ] Try an inactive product, zero/negative quantity, invalid discount and insufficient stock; confirm the sale is rejected without partial updates.
- [ ] Confirm successful sale writes Sales, SaleDetails, Products stock, Inventory movement, customer total and AuditLog consistently.
- [ ] Print a saved invoice and verify all totals against a hand calculation.
- [ ] Create a multi-line purchase; confirm purchase date, cost, stock, supplier total, PurchaseDetails, Inventory movements and AuditLog.
- [ ] Try future purchase date, invalid supplier/product and invalid quantities; confirm rejection without partial updates.

## Stock, dashboard and reports

- [ ] Make a counted-stock adjustment and verify the movement record, stock-after quantity, user and reference.
- [ ] Test low-stock and out-of-stock products, and category-level stock summaries.
- [ ] Confirm hourly, daily, monthly, 7-day, 30-day, 90-day and all-time dashboard filters are correct for sample data spanning multiple dates.
- [ ] Compare sales-by-category and inventory-by-category charts with source table calculations.
- [ ] Run all 14 report keys listed in `FEATURE-MAP.md` and compare totals with manually computed test data.
- [ ] Confirm Staff dashboard and product lists do not reveal cost/profit/purchase financial fields that the original role rules hide.

## Backup and recovery

- [ ] Create a manual backup in both Excel and SQLite modes; confirm filename, date and non-zero size.
- [ ] Close IMS Modern and test restoring the backup to a **separate test path**. Reopen that restored copy and compare record counts/totals.
- [ ] Confirm the backup delete action is Admin-only and cannot delete a file outside the app's backup folder.
- [ ] Confirm automatic backup runs once per day for ADMIN/MANAGER when enabled.
- [ ] In Excel test mode, force a controlled write error on a disposable copy; verify a failed batch rolls back or the app clearly faults and preserves the recovery path.

## Cross-mode comparison

- [ ] Create equivalent dummy data in an Excel copy and a separate SQLite database.
- [ ] Run identical sale, purchase, expense, adjustment and report scenarios in both modes.
- [ ] Compare rows, numbering, dates, rounding, stock and totals.
- [ ] Confirm no automatic sync is assumed between the two modes.

## Release gate

Do not mark this as production until the Windows build, role tests, workbook transaction tests, full report comparisons, backup restore, security review and at least one full business-day pilot with a non-live copy have passed. Document the tested Windows/Office/WebView2 versions and keep the rollback/backup procedure available to the operator.
