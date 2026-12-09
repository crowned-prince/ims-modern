# Installing the legacy VBA fixes

These files patch the **original Excel VBA UserForms**. They are not required by the new C# desktop UI. The modern application does not execute VBA code.

## Before you start

1. Make a separate copy of your `.xlsm` workbook. Do not patch the only copy.
2. Open the copy in desktop Excel and press `Alt+F11` to open the VBA editor.
3. In Project Explorer, export backups of the existing `frmSales`, `frmPurchase`, `frmAuditLog`, `modCustomers` and `modAudit` components before replacing them.
4. Keep each `.frm` file next to the same-named `.frx` file when importing a UserForm. The `.frx` files preserve the original form designer resources and controls.

## Replace the forms

For each of `frmSales`, `frmPurchase` and `frmAuditLog`:

1. In Project Explorer, right-click the existing form and choose **Remove**. Export it when prompted (or rely on your external backup from step 3).
2. In the VBA editor, choose **File → Import File…** and select the matching `.frm` from `PatchedVBA`.
3. Confirm the matching `.frx` is in the same folder before importing. Do not rename either file independently.

## Replace the modules

1. Remove the existing `modCustomers` module after exporting a backup.
2. Import `PatchedVBA\modCustomers.bas`.
3. Repeat for `modAudit` using `PatchedVBA\modAudit.bas`.
4. Do not import a second copy while an original module with the same VBA component name is still present.

## Compile and test

1. In the VBA editor, select **Debug → Compile VBAProject**. Resolve any compile error before saving.
2. Save the test workbook, close it, reopen it and sign in.
3. Open Sales: the system Walk-in Customer should be created if missing and selected by default. Add one product, confirm the customer selection remains valid, complete a test sale, then verify the Sales, SaleDetails, Products, Inventory and AuditLog tables.
4. Open Purchases: the first real supplier should be selected; the `(None)` placeholder must not be treated as a supplier. Complete a test purchase and verify Purchases, PurchaseDetails, Products, Inventory and AuditLog.
5. Open Audit Log and test Today, 7 days, Month, All time, search, user/action filters and export to a disposable Reports sheet.
6. Verify that all IDs, row totals, stock quantities and the workbook's other sheets remain correct.

## What changed

- `frmSales` calls `EnsureWalkInCustomerIfMissing` before loading the customer list, chooses Walk-in Customer when available and falls back to the first valid customer ID. It no longer asks the user to run a separate macro when Walk-in is missing.
- `frmPurchase` skips the first blank-ID `(None)` row created by `LoadSupplierCombo`, selects the first actual supplier and re-selects a valid supplier after a successful purchase.
- `modAudit` converts error/Null/Empty cells safely while building filter lists and result rows; malformed dates are skipped instead of aborting the whole log.
- `frmAuditLog` now includes the error number/source in its error message to make any remaining issue diagnosable.
- `modCustomers` adds an idempotent, non-interactive Walk-in Customer bootstrap routine.

These changes are designed around the supplied table schema. They still need a compile and acceptance test in desktop Excel before operational use.
