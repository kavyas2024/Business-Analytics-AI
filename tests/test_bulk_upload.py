import sys
import unittest
from io import BytesIO
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from bulk_upload import combine_compatible, make_unique_headers, profile_uploads
from template_mapper import fill_template, suggest_mapping, template_headers


class NamedBytesIO(BytesIO):
    def __init__(self, content, name):
        super().__init__(content)
        self.name = name


def csv_upload(name, text):
    return NamedBytesIO(text.encode("utf-8"), name)


class BulkUploadTests(unittest.TestCase):
    def test_duplicate_headers_are_made_unique(self):
        self.assertEqual(make_unique_headers(["Sales", "Sales", ""]), ["Sales", "Sales_2", "Unnamed"])

    def test_empty_csv_gets_clear_validation_message(self):
        from bulk_upload import read_upload
        with self.assertRaisesRegex(ValueError, "empty or has no readable column headers"):
            read_upload(csv_upload("empty.csv", ""))

    def test_header_only_csv_is_rejected_as_no_data_rows(self):
        from bulk_upload import read_upload
        with self.assertRaisesRegex(ValueError, "no data rows"):
            read_upload(csv_upload("headers.csv", "Region,Sales\\n"))

    def test_utf8_bom_csv_reads_clean_headers(self):
        from bulk_upload import read_upload
        upload = NamedBytesIO("\\ufeffRegion,Sales\\nNorth,10\\n".encode("utf-8"), "bom.csv")
        frame = read_upload(upload)
        self.assertEqual(list(frame.columns), ["Region", "Sales"])
        self.assertEqual(frame.iloc[0]["Region"], "North")

    def test_profile_isolates_empty_upload_failure(self):
        result = profile_uploads([csv_upload("empty.csv", "")])[0]
        self.assertEqual(result["status"], "Failed")
        self.assertIn("empty or has no readable column headers", result["error"])

    def test_each_upload_is_validated_independently(self):
        results = profile_uploads([
            csv_upload("good.csv", "Region,Sales\nNorth,10\n"),
            csv_upload("bad.txt", "not,a,supported,file"),
        ])
        self.assertEqual([r["status"] for r in results], ["Ready", "Failed"])
        self.assertEqual(results[0]["rows"], 1)

    def test_compatible_files_combine(self):
        a = pd.DataFrame({"Region": ["North"], "Sales": [10]})
        b = pd.DataFrame({"Sales": [20], "Region": ["South"]})
        combined = combine_compatible([("a", a), ("b", b)])
        self.assertEqual(list(combined.columns), ["Region", "Sales"])
        self.assertEqual(len(combined), 2)

    def test_duplicate_headers_avoid_existing_suffix_collisions(self):
        headers = make_unique_headers(["Sales", "Sales", "Sales_2", " sales ", ""])
        self.assertEqual(len(headers), len(set(name.casefold() for name in headers)))
        self.assertEqual(headers[:3], ["Sales", "Sales_2", "Sales_2_2"])

    def test_combination_aligns_case_and_column_order(self):
        first = pd.DataFrame({"Region": ["North"], "Sales": [10]})
        second = pd.DataFrame({"sales": [20], "region": ["South"]})
        combined = combine_compatible([("first.csv", first), ("second.csv", second)])
        self.assertEqual(list(combined.columns), ["Region", "Sales"])
        self.assertEqual(combined["Region"].tolist(), ["North", "South"])
        self.assertEqual(combined["Sales"].tolist(), [10, 20])

    def test_combination_rejects_duplicate_normalized_headers(self):
        first = pd.DataFrame({"Region": ["North"], "Sales": [10]})
        second = pd.DataFrame([["South", "West", 20]], columns=["Region", " region ", "Sales"])
        with self.assertRaisesRegex(ValueError, "duplicate field names"):
            combine_compatible([("first.csv", first), ("second.csv", second)])

    def test_incompatible_files_are_not_combined(self):
        with self.assertRaises(ValueError):
            combine_compatible([("a", pd.DataFrame({"A": [1]})), ("b", pd.DataFrame({"B": [2]}))])

    def test_unique_alias_mapping_only(self):
        result = suggest_mapping(["Sales", "Client"], ["Revenue", "Customer", "Unknown"])
        self.assertEqual(result["Revenue"], "Sales")
        self.assertEqual(result["Customer"], "Client")
        self.assertIsNone(result["Unknown"])

    def test_template_export_preserves_formula_and_escapes_formula_text(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = "Revenue"
        ws["B1"] = "Calculated"
        ws["B2"] = "=1+1"
        ws["A2"].number_format = "$#,##0.00"
        raw = BytesIO()
        wb.save(raw)
        source = pd.DataFrame({"Sales": ["=HYPERLINK(\"https://example.com\")", "42"]})
        mapping = {"Revenue": "Sales", "Calculated": None}
        output, audit = fill_template(raw.getvalue(), "Data", 1, 2, source, mapping)
        result = load_workbook(BytesIO(output), data_only=False)
        self.assertEqual(result["Data"]["B2"].value, "=1+1")
        self.assertTrue(str(result["Data"]["A2"].value).startswith("'="))
        self.assertEqual(result["Data"]["A2"].number_format, "$#,##0.00")
        self.assertEqual(audit["rows_written"], 2)
        self.assertIn("Calculated", audit["unmapped_fields"])

    def test_template_headers_reject_duplicate_normalized_names(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "Revenue"
        ws["B1"] = " revenue "
        raw = BytesIO()
        wb.save(raw)
        with self.assertRaisesRegex(ValueError, "duplicate or ambiguous"):
            template_headers(raw.getvalue(), "Sheet", 1)

    def test_template_headers_reject_non_positive_row(self):
        wb = Workbook()
        raw = BytesIO()
        wb.save(raw)
        with self.assertRaisesRegex(ValueError, "positive row"):
            template_headers(raw.getvalue(), "Sheet", 0)

    def test_template_headers_respect_selected_row(self):
        wb = Workbook()
        ws = wb.active
        ws["A2"] = "Employee"
        ws["B2"] = "Salary"
        raw = BytesIO()
        wb.save(raw)
        self.assertEqual(template_headers(raw.getvalue(), "Sheet", 2), [(1, "Employee"), (2, "Salary")])


if __name__ == "__main__":
    unittest.main()
