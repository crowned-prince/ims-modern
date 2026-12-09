import json
import tempfile
import unittest
from pathlib import Path

from databridge.hosted_snapshot import load_hosted_snapshot


class HostedSnapshotTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name) / "IMS Modern" / "DataBridge" / "Sessions"
        self.root.mkdir(parents=True)
        self.path = self.root / "snapshot-test.json"

    def tearDown(self):
        self.temp.cleanup()

    def write_snapshot(self, payload):
        self.path.write_text(json.dumps(payload), encoding="utf-8")

    def load(self, ticket="ticket-123", supplied="ticket-123", path=None):
        return load_hosted_snapshot(path or self.path, self.root, ticket, supplied)

    def test_loads_only_approved_business_tables_and_columns(self):
        self.write_snapshot({
            "createdAt": "2026-12-08T00:00:00Z",
            "source": "Connected SQLite database",
            "tables": {
                "Products": [{"ProductID": "PRD-1", "ProductName": "Apple", "PurchasePrice": 10, "Password": "must-not-leak"}],
                "Customers": [{"CustomerID": "CUS-1", "CustomerName": "Customer", "Phone": "private", "Email": "private@example.invalid"}],
                "Users": [{"UserID": "USR-1", "Username": "admin", "Password": "hash"}],
                "Settings": [{"SettingKey": "Secret", "SettingValue": "private"}],
            },
        })
        datasets, info = self.load()
        self.assertEqual(set(datasets), {"IMS_Products", "IMS_Customers"})
        self.assertIn("ProductName", datasets["IMS_Products"].columns)
        self.assertNotIn("Password", datasets["IMS_Products"].columns)
        self.assertNotIn("Phone", datasets["IMS_Customers"].columns)
        self.assertNotIn("Email", datasets["IMS_Customers"].columns)
        self.assertEqual(info["tables"], 2)
        self.assertEqual(info["rows"], 2)

    def test_ticket_must_match(self):
        self.write_snapshot({"tables": {"Products": []}})
        with self.assertRaises(PermissionError):
            self.load(supplied="wrong-ticket")

    def test_path_outside_session_folder_is_rejected(self):
        outside = Path(self.temp.name) / "outside.json"
        outside.write_text(json.dumps({"tables": {"Products": []}}), encoding="utf-8")
        with self.assertRaises(PermissionError):
            self.load(path=outside)

    def test_unknown_tables_are_ignored(self):
        self.write_snapshot({"tables": {"Users": [{"Password": "secret"}], "AuditLog": [], "Products": []}})
        datasets, _ = self.load()
        self.assertEqual(set(datasets), {"IMS_Products"})

    def test_invalid_record_shape_is_rejected(self):
        self.write_snapshot({"tables": {"Products": ["not-a-row"]}})
        with self.assertRaises(ValueError):
            self.load()

    def test_empty_or_invalid_payload_is_rejected(self):
        self.write_snapshot({"wrong": []})
        with self.assertRaises(ValueError):
            self.load()


if __name__ == "__main__":
    unittest.main()
