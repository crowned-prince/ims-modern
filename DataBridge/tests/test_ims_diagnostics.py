import sqlite3
import tempfile
import unittest
from pathlib import Path

import pandas as pd

from databridge.ims_diagnostics import (
    inspect_ims_sqlite, validate_ims_sqlite, compare_ims_workbook_sqlite,
    safe_workspace_frames, _connect_read_only,
)
from databridge.ims_modern import (
    WorkbookTable, prepare_master_import, prepare_sqlite_workbook_snapshot_plan,
    match_columns, validate_ims_import,
)


class ActualIMSShapeTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.db_path = Path(self.temp.name) / "ims_test.db"
        con = sqlite3.connect(self.db_path)
        con.executescript(
            """
            CREATE TABLE Categories (CategoryID TEXT PRIMARY KEY, CategoryName TEXT, Description TEXT);
            CREATE TABLE Suppliers (SupplierID TEXT PRIMARY KEY, SupplierName TEXT, ContactPerson TEXT, Phone TEXT, Email TEXT, Address TEXT, TotalPurchases REAL, CreatedDate TEXT);
            CREATE TABLE Customers (CustomerID TEXT PRIMARY KEY, CustomerName TEXT, Phone TEXT, Email TEXT, Address TEXT, TotalSpent REAL, RegistrationDate TEXT);
            CREATE TABLE Users (UserID TEXT PRIMARY KEY, Username TEXT, Password TEXT, FullName TEXT, Role TEXT, Status TEXT, CreatedDate TEXT);
            CREATE TABLE Products (ProductID TEXT PRIMARY KEY, Barcode TEXT, ProductName TEXT, Category TEXT, Brand TEXT, SupplierID TEXT, PurchasePrice REAL, SellingPrice REAL, Stock REAL, MinStock REAL, MaxStock REAL, Unit TEXT, ExpiryDate TEXT, Description TEXT, Status TEXT, CreatedDate TEXT);
            CREATE TABLE Inventory (MovementID TEXT PRIMARY KEY, MovementDate TEXT, ProductID TEXT, MovementType TEXT, Quantity REAL, StockAfter REAL, ReferenceID TEXT, UserID TEXT);
            CREATE TABLE Settings (SettingKey TEXT PRIMARY KEY, SettingValue TEXT);
            CREATE TABLE AuditLog (AuditId INTEGER PRIMARY KEY AUTOINCREMENT, LogDate TEXT, LogTime TEXT, Username TEXT, Action TEXT, RecordID TEXT, Description TEXT);
            INSERT INTO Categories VALUES ('CAT-00001','Household','Home goods');
            INSERT INTO Suppliers VALUES ('SUP-00001','Supplier','','','','',0,'2026-12-08');
            INSERT INTO Customers VALUES ('CUS-00000','Walk-in','','','',0,'2026-12-08');
            INSERT INTO Users VALUES ('USR-00001','admin','DO_NOT_EXPOSE_THIS','Admin','ADMIN','Active','2026-12-08');
            INSERT INTO Products VALUES ('PRD-00001','','Test Product','Household','','',5,10,1,0,20,'pcs',NULL,'','Active','2026-12-08');
            INSERT INTO Inventory VALUES ('MOV-00001','2026-12-08','PRD-00001','OPENING',1,1,'PRD-00001','USR-00001');
            INSERT INTO Settings VALUES ('ShopName','Private Shop');
            INSERT INTO Settings VALUES ('SetupCompleted','1');
            """
        )
        con.commit()
        con.close()

    def tearDown(self):
        self.temp.cleanup()

    def test_inspection_connection_is_read_only(self):
        conn = _connect_read_only(self.db_path)
        try:
            with self.assertRaises(sqlite3.OperationalError):
                conn.execute("INSERT INTO Categories VALUES ('CAT-99999', 'Must not write', '')")
        finally:
            conn.close()

    def test_read_only_inspection_supports_paths_with_uri_reserved_characters(self):
        special_path = Path(self.temp.name) / "IMS # 100% snapshot copy.db"
        con = sqlite3.connect(special_path)
        con.execute("CREATE TABLE Products (ProductID TEXT PRIMARY KEY, ProductName TEXT)")
        con.execute("INSERT INTO Products VALUES ('PRD-00001', 'Safe test row')")
        con.commit()
        con.close()
        info = inspect_ims_sqlite(special_path)
        self.assertEqual(info["tables"]["Products"]["row_count"], 1)
        self.assertEqual(info["frames"]["products"].iloc[0]["ProductName"], "Safe test row")

    def test_inspection_does_not_load_protected_tables(self):
        info = inspect_ims_sqlite(self.db_path)
        self.assertNotIn("users", info["frames"])
        self.assertNotIn("settings", info["frames"])
        self.assertNotIn("audit_log", info["frames"])
        self.assertEqual(info["tables"]["Users"]["row_count"], 1)
        self.assertEqual(set(info["tables"]["Settings"]["setting_keys"]), {"ShopName", "SetupCompleted"})
        self.assertNotIn("DO_NOT_EXPOSE_THIS", repr(info))
        self.assertNotIn("Private Shop", repr(info))
        safe = safe_workspace_frames(info)
        self.assertNotIn("users", safe)
        self.assertNotIn("settings", safe)

    def test_database_checks_integrity_and_stock_ledger(self):
        issues = validate_ims_sqlite(self.db_path)
        codes = set(issues["Code"])
        self.assertIn("SQLITE_INTEGRITY_OK", codes)
        self.assertIn("NO_DECLARED_FOREIGN_KEYS", codes)
        self.assertIn("STOCK_LEDGER_MATCH", codes)
        self.assertNotIn("BROKEN_REFERENCE", codes)

    def test_logical_reference_error_is_reported(self):
        con = sqlite3.connect(self.db_path)
        con.execute("UPDATE Products SET Category='Missing Category'")
        con.commit()
        con.close()
        issues = validate_ims_sqlite(self.db_path)
        self.assertIn("BROKEN_REFERENCE", set(issues["Code"]))

    def test_column_pairing_maps_excel_stock_movement_to_sql_inventory(self):
        workbook_tables = {
            "tblProducts": WorkbookTable("tblProducts", "Products", pd.DataFrame(columns=["ProductID", "ProductName"])),
            "tblStockMovements": WorkbookTable("tblStockMovements", "Inventory", pd.DataFrame(columns=["MovementID", "MovementDate", "ProductID", "MovementType", "Quantity", "StockAfter", "ReferenceID", "UserID"])),
            "tblSettings": WorkbookTable("tblSettings", "Settings", pd.DataFrame(columns=["SettingKey", "SettingValue"]), 1, {"setting_keys": ["ShopName"]}),
            "tblUsers": WorkbookTable("tblUsers", "Users", pd.DataFrame(columns=["UserID", "Password"]), 1),
            "tblAuditLog": WorkbookTable("tblAuditLog", "AuditLog", pd.DataFrame(columns=["LogDate", "LogTime", "Username", "Action", "RecordID", "Description"])),
        }
        info = inspect_ims_sqlite(self.db_path)
        report = compare_ims_workbook_sqlite(workbook_tables, info)
        stock = report.loc[report["Excel table"] == "tblStockMovements"].iloc[0]
        self.assertEqual(stock["SQLite table"], "Inventory")
        self.assertEqual(stock["Result"], "SCHEMA MATCH")
        settings = report.loc[report["Excel table"] == "tblSettings"].iloc[0]
        self.assertEqual(settings["Result"], "SETTING KEY DIFFERENCE")
        audit = report.loc[report["Excel table"] == "tblAuditLog"].iloc[0]
        self.assertEqual(audit["Result"], "SAFE EXTRA SQL KEY")
        self.assertEqual(audit["SQLite-only columns"], "AuditId")

    def test_missing_selected_sqlite_table_requires_review(self):
        info = inspect_ims_sqlite(self.db_path)
        frames = dict(info["frames"])
        frames.pop("stock_movements")
        workbook_tables = {
            "tblProducts": WorkbookTable("tblProducts", "Products", pd.DataFrame(columns=["ProductID", "ProductName"])),
            "tblStockMovements": WorkbookTable("tblStockMovements", "Inventory", pd.DataFrame(columns=["MovementID", "MovementDate", "ProductID", "MovementType", "Quantity", "StockAfter", "ReferenceID", "UserID"])),
        }
        _, report = prepare_sqlite_workbook_snapshot_plan(frames, workbook_tables, ["tblProducts", "tblStockMovements"])
        row = report.loc[report["Excel table"] == "tblStockMovements"].iloc[0]
        self.assertTrue(str(row["Status"]).startswith("REVIEW"))

    def test_snapshot_plan_skips_credentials_and_settings_but_includes_business_data(self):
        info = inspect_ims_sqlite(self.db_path)
        workbook_tables = {
            "tblProducts": WorkbookTable("tblProducts", "Products", pd.DataFrame(columns=["ProductID", "ProductName"])),
            "tblStockMovements": WorkbookTable("tblStockMovements", "Inventory", pd.DataFrame(columns=["MovementID", "MovementDate", "ProductID", "MovementType", "Quantity", "StockAfter", "ReferenceID", "UserID"])),
            "tblUsers": WorkbookTable("tblUsers", "Users", pd.DataFrame(columns=["UserID", "Password"]), 1),
            "tblSettings": WorkbookTable("tblSettings", "Settings", pd.DataFrame(columns=["SettingKey", "SettingValue"]), 1),
        }
        plan, report = prepare_sqlite_workbook_snapshot_plan(info["frames"], workbook_tables)
        self.assertIn("tblProducts", plan)
        self.assertIn("tblStockMovements", plan)
        self.assertNotIn("tblUsers", plan)
        self.assertNotIn("tblSettings", plan)
        self.assertEqual(len(plan["tblProducts"]), 1)


class MasterImportPreparationTests(unittest.TestCase):
    def test_sequential_id_is_generated_after_existing_ids(self):
        source = pd.DataFrame({"Item Name": ["New item"], "Category": ["Household"], "Current Stock": [0]})
        mapping = {"Item Name": "ProductName", "Category": "Category", "Current Stock": "Stock"}
        existing = pd.DataFrame({"ProductID": ["PRD-00001", "PRD-00009"]})
        prepared, prepared_mapping, meta = prepare_master_import(source, "tblProducts", mapping, existing=existing)
        self.assertEqual(meta["generated"], 1)
        self.assertEqual(prepared[meta["source_column"]].iloc[0], "PRD-00010")
        self.assertEqual(prepared_mapping[meta["source_column"]], "ProductID")
        self.assertNotIn("ProductID", source.columns)

    def test_supplied_primary_key_is_preserved(self):
        source = pd.DataFrame({"SKU": ["MY-SKU-1"], "Item Name": ["New item"]})
        mapping = {"SKU": "ProductID", "Item Name": "ProductName"}
        prepared, prepared_mapping, meta = prepare_master_import(source, "tblProducts", mapping)
        self.assertEqual(prepared["SKU"].iloc[0], "MY-SKU-1")
        self.assertEqual(meta["generated"], 0)
        self.assertEqual(prepared_mapping["SKU"], "ProductID")

    def test_primary_key_is_required_by_validator(self):
        source = pd.DataFrame({"Item Name": ["New item"]})
        issues = validate_ims_import(source, "tblProducts", {"Item Name": "ProductName"}, existing=pd.DataFrame(columns=["ProductID", "ProductName"]))
        self.assertIn("PRIMARY_KEY_UNMAPPED", set(issues["Code"]))


if __name__ == "__main__":
    unittest.main()
