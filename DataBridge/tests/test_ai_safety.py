from __future__ import annotations

import importlib.util
import unittest

HAS_AI_RUNTIME = importlib.util.find_spec("duckdb") is not None and importlib.util.find_spec("sqlglot") is not None


@unittest.skipUnless(HAS_AI_RUNTIME, "DuckDB and sqlglot are installed from DataBridge/requirements.txt on the build/runtime PC")
class AiSafetyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from databridge.ai import _validate_read_only_sql, validate_local_ollama_url
        cls.validate_sql = staticmethod(_validate_read_only_sql)
        cls.validate_url = staticmethod(validate_local_ollama_url)

    def test_local_ollama_loopback_addresses_are_accepted(self):
        self.assertEqual(self.validate_url("http://localhost:11434"), "http://localhost:11434")
        self.assertEqual(self.validate_url("http://127.0.0.1:11434/"), "http://127.0.0.1:11434")
        self.assertEqual(self.validate_url("http://[::1]:11434"), "http://[::1]:11434")

    def test_remote_or_malformed_ollama_urls_are_rejected(self):
        for url in (
            "https://localhost:11434",
            "http://example.com:11434",
            "http://192.168.1.5:11434",
            "http://localhost:11435",
            "http://user:secret@localhost:11434",
            "http://localhost:11434/?token=secret",
        ):
            with self.subTest(url=url), self.assertRaises(ValueError):
                self.validate_url(url)

    def test_only_one_select_from_allowed_table_is_accepted(self):
        self.assertEqual(
            self.validate_sql("SELECT ProductName FROM IMS_Products", {"IMS_Products"}),
            "SELECT ProductName FROM IMS_Products",
        )

    def test_write_multiple_or_external_queries_are_rejected(self):
        blocked = (
            "UPDATE IMS_Products SET Stock = 0",
            "SELECT * FROM IMS_Products; DELETE FROM IMS_Products",
            "SELECT * FROM IMS_Unknown",
            "SELECT * FROM read_csv_auto('C:/private.csv')",
            "SELECT * FROM parquet_scan('https://example.com/data.parquet')",
        )
        for sql in blocked:
            with self.subTest(sql=sql), self.assertRaises(ValueError):
                self.validate_sql(sql, {"IMS_Products"})


if __name__ == "__main__":
    unittest.main()
