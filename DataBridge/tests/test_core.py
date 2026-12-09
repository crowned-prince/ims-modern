import unittest
import pandas as pd
from io import BytesIO
from databridge.io import dataframe_to_excel_bytes
from databridge.transform import clean_dataframe, combine_dataframes, convert_column, normalize_columns
from databridge.naming import safe_identifier, unique_name

class TransformTests(unittest.TestCase):
    def test_normalize_unique_columns(self):
        frame = pd.DataFrame([[1, 2, 3]], columns=["Product Name", "product-name", "Sales ($)"])
        result = normalize_columns(frame)
        self.assertEqual(list(result.columns), ["product_name", "product_name_2", "sales"])

    def test_clean_trim_duplicates_and_fill(self):
        frame = pd.DataFrame({"name": [" A ", " A ", None], "qty": [1, 1, None]})
        result, report = clean_dataframe(frame, trim_text=True, drop_duplicates=True, fill_missing="unknown")
        self.assertEqual(len(result), 2)
        self.assertEqual(report["duplicates_removed"], 1)
        self.assertEqual(result.loc[1, "name"], "unknown")

    def test_append_union(self):
        left = pd.DataFrame({"a": [1], "b": [2]})
        right = pd.DataFrame({"a": [3], "c": [4]})
        result = combine_dataframes(left, right, "Append rows", schema_mode="Union")
        self.assertEqual(list(result.columns), ["a", "b", "c"])
        self.assertEqual(len(result), 2)

    def test_join(self):
        left = pd.DataFrame({"id": [1, 2], "name": ["A", "B"]})
        right = pd.DataFrame({"code": [1, 2], "value": [10, 20]})
        result = combine_dataframes(left, right, "Join columns", left_on="id", right_on="code", how="inner")
        self.assertEqual(len(result), 2)
        self.assertIn("value", result.columns)

    def test_type_conversion_reports_failures(self):
        frame = pd.DataFrame({"qty": ["2", "bad", "4"]})
        result, failures = convert_column(frame, "qty", "Integer")
        self.assertEqual(failures, 1)
        self.assertEqual(int(result["qty"].iloc[0]), 2)

    def test_integer_conversion_does_not_round_fractional_values(self):
        frame = pd.DataFrame({"qty": ["2.5", "3"]})
        result, failures = convert_column(frame, "qty", "Integer")
        self.assertEqual(failures, 1)
        self.assertTrue(pd.isna(result["qty"].iloc[0]))
        self.assertEqual(int(result["qty"].iloc[1]), 3)

    def test_text_fill_handles_nullable_numeric_columns(self):
        frame = pd.DataFrame({"qty": pd.Series([1, None], dtype="Int64")})
        result, report = clean_dataframe(frame, trim_text=False, fill_missing="unknown")
        self.assertEqual(result.loc[1, "qty"], "unknown")
        self.assertEqual(report["missing_filled"], 1)

    def test_nested_json_values_can_be_deduplicated(self):
        frame = pd.DataFrame({"payload": [[1, 2], [1, 2], {"x": 1}]})
        result, report = clean_dataframe(frame, trim_text=False, drop_duplicates=True)
        self.assertEqual(len(result), 2)
        self.assertEqual(report["duplicates_removed"], 1)

    def test_timezone_aware_dates_export_to_excel(self):
        frame = pd.DataFrame({"when": pd.to_datetime(["2026-12-06T09:00:00+05:00"])})
        payload = dataframe_to_excel_bytes(frame)
        self.assertTrue(payload.startswith(b"PK"))

    def test_safe_name(self):
        self.assertEqual(safe_identifier("2026 Sales!"), "t_2026_sales")
        self.assertEqual(unique_name("data", {"data", "data_2"}), "data_3")

if __name__ == "__main__":
    unittest.main()
