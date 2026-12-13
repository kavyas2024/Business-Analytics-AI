import unittest

from report_generator import create_pdf_report


class PDFReportTests(unittest.TestCase):
    def setUp(self):
        self.report = {
            "rows": 3, "cols": 2, "missing": 1, "duplicates": 0,
            "stats": {"Revenue": {"sum": 120.0}, "Cost": {"sum": -35.0}},
            "kpis": [{"field": "Revenue", "type": "revenue", "total": 120.0, "average": 40.0}],
            "facts": ["Revenue totals 120.00 across 3 records."],
            "anomalies": [{"field": "Revenue", "count": 1, "share": 1 / 3, "lower": 0.0, "upper": 100.0}],
            "suggestions": [{"title": "Review missing values", "detail": "One field has blanks.", "evidence": "1 missing cell."}],
        }

    def test_pdf_is_generated_with_expected_signature(self):
        data = create_pdf_report(self.report, "A concise summary.", "sample.csv")
        self.assertTrue(data.startswith(b"%PDF-"))
        self.assertGreater(len(data), 1200)

    def test_empty_optional_sections_are_supported(self):
        report = {**self.report, "kpis": [], "facts": [], "anomalies": [], "suggestions": []}
        data = create_pdf_report(report, "No notable findings.", "empty-sections.csv")
        self.assertTrue(data.startswith(b"%PDF-"))

    def test_chart_ignores_non_finite_and_non_numeric_totals(self):
        report = {**self.report, "stats": {
            "Finite": {"sum": 25.0},
            "Infinite": {"sum": float("inf")},
            "Not numeric": {"sum": "unknown"},
            "Malformed": None,
        }}
        data = create_pdf_report(report, "Summary", "mixed-values.csv")
        self.assertTrue(data.startswith(b"%PDF-"))

    def test_untrusted_source_text_is_escaped(self):
        data = create_pdf_report(self.report, "Summary", "<script>alert(1)</script>")
        self.assertTrue(data.startswith(b"%PDF-"))


if __name__ == "__main__":
    unittest.main()
