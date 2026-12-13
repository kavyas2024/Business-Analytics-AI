import unittest
from io import BytesIO
import pandas as pd
from openpyxl import load_workbook

from excel_report_generator import create_excel_report


class ExcelReportTests(unittest.TestCase):
    def setUp(self):
        self.frame = pd.DataFrame({
            "Region": ["North", "South", "North"],
            "Revenue": [100.0, 20.0, 50.0],
            "Comment": ["normal", "=1+1", "review"],
        })
        self.report = {
            "rows": 3, "cols": 3, "missing": 0, "duplicates": 0,
            "kpis": [{"field": "Revenue", "type": "revenue", "total": 170.0, "average": 56.67}],
            "facts": ["Revenue totals 170 across 3 records."],
            "anomalies": [{"field": "Revenue", "count": 1, "share": 1 / 3, "lower": 0.0, "upper": 100.0}],
            "suggestions": [{"title": "Review values", "detail": "Inspect the high value.", "evidence": "One flag."}],
        }

    def workbook(self, data):
        self.assertTrue(data.startswith(b"PK"))
        return load_workbook(BytesIO(data), data_only=False)

    def test_workbook_contains_expected_sheets_and_kpi_chart(self):
        wb = self.workbook(create_excel_report(self.report, "Summary", "sample.csv", self.frame))
        self.assertEqual(wb.sheetnames, [
            "Executive Summary", "KPI Analysis", "Data Quality", "Verified Facts",
            "Statistical Flags", "Investigation Prompts", "Raw Data",
        ])
        self.assertEqual(wb["KPI Analysis"]["A2"].value, "Revenue")
        self.assertEqual(len(wb["Executive Summary"]._charts), 1)
        self.assertEqual(wb["Raw Data"]["C3"].value, "'=1+1")

    def test_custom_dashboard_chart_is_generated(self):
        config = {"dimension": "Region", "measure": "Revenue", "aggregation": "Sum", "chart_type": "Bar"}
        wb = self.workbook(create_excel_report(self.report, "Summary", "sample.csv", self.frame,
                                               dashboard_config=config))
        self.assertIn("Interactive Dashboard", wb.sheetnames)
        dashboard = wb["Interactive Dashboard"]
        self.assertEqual(dashboard["A8"].value, "Region")
        self.assertEqual(dashboard["B9"].value, 150.0)
        self.assertEqual(len(dashboard._charts), 1)

    def test_dashboard_record_count(self):
        config = {"dimension": "Region", "measure": None, "aggregation": "Count", "chart_type": "Pie"}
        wb = self.workbook(create_excel_report(self.report, "Summary", "sample.csv", self.frame,
                                               dashboard_config=config))
        self.assertIn("Interactive Dashboard", wb.sheetnames)
        self.assertEqual(wb["Interactive Dashboard"]["B9"].value, 2.0)
        self.assertEqual(len(wb["Interactive Dashboard"]._charts), 1)

    def test_raw_data_can_be_omitted(self):
        wb = self.workbook(create_excel_report(
            self.report, "Summary", "sample.csv", self.frame, include_raw_data=False
        ))
        self.assertNotIn("Raw Data", wb.sheetnames)
        self.assertIn("omitted", wb["Executive Summary"]["A22"].value)

    def test_empty_optional_sections_and_non_finite_kpis(self):
        report = {**self.report, "kpis": [
            {"field": "Bad", "type": "measure", "total": float("inf"), "average": float("nan")}
        ], "facts": [], "anomalies": [], "suggestions": []}
        wb = self.workbook(create_excel_report(report, "Summary", "empty.csv", self.frame))
        self.assertEqual(wb["Verified Facts"].max_row, 1)
        self.assertEqual(len(wb["Executive Summary"]._charts), 0)
        self.assertEqual(wb["Statistical Flags"].max_row, 1)

    def test_formula_like_untrusted_text_is_kept_literal(self):
        wb = self.workbook(create_excel_report(self.report, "Summary", "sample.csv", self.frame))
        self.assertEqual(wb["Raw Data"]["C3"].data_type, "s")
        self.assertEqual(wb["Raw Data"]["C3"].value, "'=1+1")


