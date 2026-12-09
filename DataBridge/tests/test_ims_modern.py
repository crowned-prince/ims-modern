import unittest
import pandas as pd
from databridge.ims_modern import (
    TABLE_PROFILES, can_import_table, identify_ims_table, match_columns,
    validate_ims_import, SAFE_MASTER_ENTITIES, prepare_master_import,
    _append_rows_via_excel_com,
)


class IMSProfileTests(unittest.TestCase):
    def test_documented_excel_table_profile_has_13_tables(self):
        self.assertEqual(len(TABLE_PROFILES), 13)
        self.assertIsNotNone(identify_ims_table("tblProducts"))
        self.assertIsNotNone(identify_ims_table("tblSaleDetails"))

    def test_only_master_tables_are_importable(self):
        for name in ("tblProducts", "tblCategories", "tblSuppliers", "tblCustomers"):
            self.assertTrue(can_import_table(name), name)
        for name in ("tblUsers", "tblSales", "tblSaleDetails", "tblPurchases", "tblPurchaseDetails", "tblStockMovements", "tblExpenses", "tblSettings", "tblAuditLog"):
            self.assertFalse(can_import_table(name), name)

    def test_intelligent_mapping_recognizes_common_inventory_headers(self):
        result = match_columns(
            ["Item Code", "Item Name", "EAN", "Cost Price", "Qty On Hand"],
            ["ProductID", "ProductName", "Barcode", "PurchasePrice", "CurrentStock"],
            "tblProducts",
        )
        pairs = {r["Source column"]: r["Target column"] for r in result.to_dict("records")}
        self.assertEqual(pairs["Item Code"], "ProductID")
        self.assertEqual(pairs["Item Name"], "ProductName")
        self.assertEqual(pairs["EAN"], "Barcode")
        self.assertEqual(pairs["Cost Price"], "PurchasePrice")
        self.assertEqual(pairs["Qty On Hand"], "CurrentStock")

    def test_ambiguous_near_match_does_not_force_mapping(self):
        result = match_columns(["Name"], ["ProductName", "ProductTitle"], "tblProducts")
        self.assertEqual(result.loc[0, "Target column"], "")

    def test_validation_detects_missing_names_negative_price_and_duplicate_barcode(self):
        source = pd.DataFrame({
            "Item Name": ["Apple", "", "Pear"],
            "EAN": ["100", "100", "300"],
            "Cost Price": [10, -1, "bad"],
        })
        mapping = {"Item Name": "ProductName", "EAN": "Barcode", "Cost Price": "PurchasePrice"}
        existing = pd.DataFrame(columns=["ProductName", "Barcode", "PurchasePrice"])
        issues = validate_ims_import(source, "tblProducts", mapping, existing=existing)
        codes = set(issues["Code"])
        self.assertIn("REQUIRED_VALUE_MISSING", codes)
        self.assertIn("DUPLICATE_IN_IMPORT", codes)
        self.assertIn("NEGATIVE_VALUE", codes)
        self.assertIn("INVALID_NUMBER", codes)

    def test_nonzero_product_stock_is_rejected_to_protect_stock_ledger(self):
        source = pd.DataFrame({"Item Name": ["Apple"], "Current Qty": [25]})
        mapping = {"Item Name": "ProductName", "Current Qty": "CurrentStock"}
        target = pd.DataFrame(columns=["ProductName", "CurrentStock"])
        issues = validate_ims_import(source, "tblProducts", mapping, existing=target)
        self.assertIn("STOCK_LEDGER_REQUIRED", set(issues["Code"]))

    def test_missing_ims_primary_key_is_generated_sequentially(self):
        source = pd.DataFrame({"Item Name": ["Pear"], "Current Stock": [0]})
        mapping = {"Item Name": "ProductName", "Current Stock": "Stock"}
        existing = pd.DataFrame({"ProductID": ["PRD-00002"]})
        prepared, prepared_mapping, info = prepare_master_import(source, "tblProducts", mapping, existing=existing)
        self.assertEqual(prepared[info["source_column"]].iloc[0], "PRD-00003")
        self.assertEqual(prepared_mapping[info["source_column"]], "ProductID")
        self.assertEqual(info["generated"], 1)

    def test_transaction_table_is_blocked(self):
        source = pd.DataFrame({"Invoice": [1]})
        issues = validate_ims_import(source, "tblSales", {"Invoice": "Invoice"})
        self.assertIn("WRITE_PROTECTED", set(issues["Code"]))


class WorkbookAndSqlIntegrationTests(unittest.TestCase):
    def test_inspects_real_named_excel_table_headers(self):
        try:
            from io import BytesIO
            from openpyxl import Workbook
            from openpyxl.worksheet.table import Table, TableStyleInfo
            from databridge.ims_modern import read_ims_workbook_tables
        except ImportError:
            self.skipTest("openpyxl not installed")
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Products"
        sheet.append(["ProductID", "ProductName", "Barcode", "PurchasePrice", "CurrentStock"])
        sheet.append([1, "Apple", "100", 2.5, 12])
        table = Table(displayName="tblProducts", ref="A1:E2")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        sheet.add_table(table)
        stream = BytesIO()
        workbook.save(stream)
        found = read_ims_workbook_tables(stream.getvalue(), "ims_test.xlsx")
        self.assertIn("tblProducts", found)
        self.assertEqual(found["tblProducts"].worksheet, "Products")
        self.assertEqual(found["tblProducts"].frame.loc[0, "ProductName"], "Apple")

    def test_protected_workbook_values_are_redacted(self):
        from io import BytesIO
        from openpyxl import Workbook
        from openpyxl.worksheet.table import Table
        from databridge.ims_modern import read_ims_workbook_tables
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Users"
        sheet.append(["UserID", "Username", "Password", "FullName", "Role", "Status", "CreatedDate"])
        sheet.append(["USR-00001", "operator", "SHOULD_NOT_ESCAPE", "Operator", "USER", "Active", "2026-01-01"])
        sheet.add_table(Table(displayName="tblUsers", ref="A1:G2"))
        stream = BytesIO()
        workbook.save(stream)
        found = read_ims_workbook_tables(stream.getvalue(), "ims_users_test.xlsx")
        self.assertEqual(found["tblUsers"].record_count, 1)
        self.assertTrue(found["tblUsers"].frame.empty)
        self.assertNotIn("SHOULD_NOT_ESCAPE", str(found["tblUsers"].frame.to_dict()))

    def test_empty_excel_template_table_has_zero_records(self):
        from io import BytesIO
        from openpyxl import Workbook
        from openpyxl.worksheet.table import Table
        from databridge.ims_modern import read_ims_workbook_tables
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Products"
        sheet.append(["ProductID", "ProductName"])
        sheet.add_table(Table(displayName="tblProducts", ref="A1:B2"))
        stream = BytesIO()
        workbook.save(stream)
        found = read_ims_workbook_tables(stream.getvalue(), "ims_empty_test.xlsx")
        self.assertEqual(found["tblProducts"].record_count, 0)
        self.assertTrue(found["tblProducts"].frame.empty)

    def test_excel_com_writer_reuses_blank_template_row(self):
        class WriteRange:
            def __init__(self, record): self.record = record
            def Resize(self, rows, cols):
                self.record["resize"] = (rows, cols)
                return self
            @property
            def Value(self): return self.record.get("value")
            @Value.setter
            def Value(self, value): self.record["value"] = value

        class Rows:
            def __init__(self, parent, count=1): self.parent, self.Count = parent, count
            def __call__(self, row_number):
                self.parent["start_row"] = row_number
                return self
            def Resize(self, rows, cols):
                self.parent["resize"] = (rows, cols)
                return self
            @property
            def Value(self): return self.parent.get("value")
            @Value.setter
            def Value(self, value): self.parent["value"] = value

        class Column:
            def __init__(self, name):
                self.Name = name
                self.record = {}
                self.DataBodyRange = type("ColumnBody", (), {})()
                self.DataBodyRange.Rows = Rows(self.record)

        class Columns:
            def __init__(self, names):
                self.items = [Column(n) for n in names]
                self.Count = len(names)
            def __call__(self, index): return self.items[index - 1]

        class Worksheet:
            def Cells(self, row, col): return (row, col)
            def Range(self, first, last): self.resized_to = (first, last); return self.resized_to

        class ListObject:
            def __init__(self):
                self.ListColumns = Columns(["ProductID", "ProductName"])
                self.DataBodyRange = type("Body", (), {})()
                self.DataBodyRange.Value = (None, None)  # Excel template's blank ListRow
                self.DataBodyRange.Rows = type("BodyRows", (), {"Count": 1})()
                self.HeaderRowRange = type("Header", (), {"Row": 1})()
                self.Range = type("TableRange", (), {"Column": 1})()
                self.Parent = Worksheet()
                self.resized = None
            def Resize(self, target): self.resized = target

        table = ListObject()
        rows = _append_rows_via_excel_com(
            table,
            pd.DataFrame({"ProductID": ["PRD-00001"], "ProductName": ["Ice"]}),
            {"ProductID": "ProductID", "ProductName": "ProductName"},
        )
        self.assertEqual(rows, 1)
        self.assertEqual(table.ListColumns(1).DataBodyRange.Rows.parent["start_row"], 1)
        self.assertEqual(table.ListColumns(2).DataBodyRange.Rows.parent["start_row"], 1)

    def test_sqlite_copy_and_master_import_leave_original_untouched(self):
        import tempfile
        from pathlib import Path
        from sqlalchemy import create_engine, text
        from databridge.ims_modern import create_sqlite_copy, append_to_sql_table
        with tempfile.TemporaryDirectory() as temp_dir:
            original_path = Path(temp_dir) / "ims_test.db"
            engine = create_engine(f"sqlite:///{original_path}")
            with engine.begin() as connection:
                connection.execute(text("CREATE TABLE products (ProductID INTEGER PRIMARY KEY, ProductName TEXT NOT NULL, Barcode TEXT UNIQUE, PurchasePrice REAL, CurrentStock INTEGER)"))
                connection.execute(text("INSERT INTO products (ProductID, ProductName, Barcode, PurchasePrice, CurrentStock) VALUES (1, 'Apple', '100', 2.5, 12)"))
            copied_engine, copy_name, copy_path = create_sqlite_copy(engine, temp_dir)
            incoming = pd.DataFrame({"ProductID": [2], "ProductName": ["Pear"], "Barcode": ["200"], "PurchasePrice": [3.0], "CurrentStock": [8]})
            inserted = append_to_sql_table(incoming, copied_engine, "products", {c: c for c in incoming.columns})
            with engine.connect() as connection:
                original_count = connection.execute(text("SELECT COUNT(*) FROM products")).scalar_one()
            with copied_engine.connect() as connection:
                copied_count = connection.execute(text("SELECT COUNT(*) FROM products")).scalar_one()
            engine.dispose()
            copied_engine.dispose()
            self.assertEqual(inserted, 1)
            self.assertEqual(original_count, 1)
            self.assertEqual(copied_count, 2)
            self.assertTrue(Path(copy_path).exists())
            self.assertIn("DataBridge", copy_name)

    def test_excel_com_text_values_are_formula_neutralized(self):
        from databridge.ims_modern import _excel_value
        self.assertEqual(_excel_value("=HYPERLINK('https://example.invalid')", protect_formulas=True), "'=HYPERLINK('https://example.invalid')")
        self.assertEqual(_excel_value("=HYPERLINK('https://example.invalid')"), "=HYPERLINK('https://example.invalid')")

    def test_sql_not_null_columns_without_defaults_must_be_mapped(self):
        source = pd.DataFrame({"Item Name": ["Apple"]})
        issues = validate_ims_import(
            source, "products", {"Item Name": "ProductName"},
            existing=pd.DataFrame(columns=["ProductName", "RequiredFlag"]),
            required_target_columns=["RequiredFlag"],
        )
        self.assertIn("SQL_REQUIRED_COLUMN_UNMAPPED", set(issues["Code"]))


if __name__ == "__main__":
    unittest.main()
