from __future__ import annotations

import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def read(relative: str) -> str:
    return (ROOT / relative).read_text(encoding="utf-8", errors="replace")


class UnifiedRegressionContracts(unittest.TestCase):
    def test_sales_form_bootstraps_and_selects_walk_in(self) -> None:
        sales = read("PatchedVBA/frmSales.frm")
        self.assertIn("modCustomers.EnsureWalkInCustomerIfMissing", sales)
        self.assertIn("modCustomers.WALK_IN_ID", sales)
        self.assertIn("first valid customer ID", sales)
        self.assertIn("If Len(customerID) = 0 Then", sales)

    def test_purchase_form_skips_blank_supplier_placeholder(self) -> None:
        purchase = read("PatchedVBA/frmPurchase.frm")
        self.assertIn("SelectFirstSupplier", purchase)
        self.assertIn("supplierID = Trim$(CStr(cb.List(i, 0)))", purchase)
        self.assertIn("If Len(supplierID) > 0 Then", purchase)
        self.assertNotIn('Cmb("cmbSupplier").ListIndex = -1\n    Txt("txtPurchaseDate")', purchase)

    def test_legacy_audit_log_handles_dirty_cells(self) -> None:
        audit = read("PatchedVBA/modAudit.bas")
        self.assertIn("Private Function AuditText", audit)
        self.assertIn("If IsError(v) Then Exit Function", audit)
        self.assertIn("Private Function TryAuditDate", audit)
        self.assertIn("TryAuditDate(data(i, colDate), dt)", audit)
        self.assertIn("AuditText(data(i, colDesc))", audit)

    def test_modern_audit_log_is_newest_first_and_searchable(self) -> None:
        backend = read("src/IMS.Modern/Services/ImsApplication.cs")
        frontend = read("src/IMS.Modern/Frontend/app.js")
        self.assertIn('table.Equals("AuditLog", StringComparison.OrdinalIgnoreCase)', backend)
        self.assertIn('OrderByDescending(row => DateOf(row, "LogDate"))', backend)
        self.assertIn('id="auditSearch"', frontend)
        self.assertIn('id="auditRows"', frontend)

    def test_modern_transactions_use_strict_inputs_and_atomic_store_batch(self) -> None:
        app = read("src/IMS.Modern/Services/ImsApplication.cs")
        self.assertIn('InputNumber(line.GetValueOrDefault("quantity"), "Sale quantity")', app)
        self.assertIn('RequiredInputDate(p.GetValueOrDefault("purchaseDate"), "Purchase date")', app)
        self.assertIn('InputNumber(line.GetValueOrDefault("unitCost"), "Purchase unit cost")', app)
        self.assertIn("_store!.Apply(changes);", app)
        self.assertIn("if (!double.IsFinite(grandTotal))", app)

    def test_frontend_validates_party_separately_from_cart_lines(self) -> None:
        js = read("src/IMS.Modern/Frontend/app.js")
        self.assertIn("const partyRows = kind === 'sale' ? state.lookups.customers : state.lookups.suppliers", js)
        self.assertIn("const selectedParty = partyRows.find", js)
        self.assertIn("const lines = state.cart.map(x => ({ ...x }));", js)

    def test_shared_admin_is_profile_scoped_and_hash_only(self) -> None:
        store = read("src/IMS.Modern/Security/AdminIdentityStore.cs")
        app = read("src/IMS.Modern/Services/ImsApplication.cs")
        self.assertIn("Environment.SpecialFolder.LocalApplicationData", store)
        self.assertIn("PasswordHash TEXT NOT NULL", store)
        self.assertIn('D("Password", shared.PasswordHash', app)
        self.assertIn('D("Password", newHash)', app)
        self.assertNotIn('"PlaintextPassword"', app)

    def test_dashboard_graphs_guard_against_non_finite_math(self) -> None:
        app = read("src/IMS.Modern/Services/ImsApplication.cs")
        js = read("src/IMS.Modern/Frontend/app.js")
        self.assertIn("SafeAggregate", app)
        self.assertIn("SafeProduct", app)
        self.assertIn("double.IsFinite(next)", app)
        self.assertIn("Number.isFinite(parsed)", js)

    def test_dashboard_includes_orphan_product_categories_and_masks_staff_finance(self) -> None:
        app = read("src/IMS.Modern/Services/ImsApplication.cs")
        js = read("src/IMS.Modern/Frontend/app.js")
        self.assertIn(".Concat(products.Select(product => S(product, \"Category\").Trim()))", app)
        self.assertIn("revenueToday = isStaff ? 0d : revenueToday", app)
        self.assertIn("'Sales today'", js)

    def test_databridge_sql_is_read_only_and_snapshot_allowlisted(self) -> None:
        ai = read("DataBridge/databridge/ai.py")
        loader = read("DataBridge/databridge/hosted_snapshot.py")
        self.assertIn("duckdb.StatementType.SELECT", ai)
        self.assertIn('"enable_external_access": "false"', ai)
        self.assertIn("HOSTED_SAFE_COLUMNS", loader)
        self.assertIn("hmac.compare_digest", loader)
        self.assertIn("MAX_SNAPSHOT_BYTES", loader)

    def test_private_business_data_is_ignored_by_git(self) -> None:
        ignore = read(".gitignore")
        self.assertIn("/UserData/", ignore)
        self.assertIn("/Original/", ignore)
        self.assertIn("/OriginalVBA/", ignore)


if __name__ == "__main__":
    unittest.main(verbosity=2)
