import sys
import unittest
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from calculation_engine import calculate_metric, calculate_ratio, evaluate_formula


class CalculationEngineTests(unittest.TestCase):
    def setUp(self):
        self.df = pd.DataFrame({
            "Revenue": [100.0, 200.0, 0.0, 150.0],
            "Total Cost": [60.0, 120.0, 0.0, 90.0],
            "Profit": [40.0, 80.0, 0.0, 60.0],
            "Region": ["North", "South", "North", "South"],
        })

    def test_aggregate_metrics(self):
        self.assertEqual(calculate_metric(self.df, "Revenue", "Sum"), 450.0)
        self.assertEqual(calculate_metric(self.df, "Revenue", "Count"), 4)
        # Four distinct values: 0, 100, 150, and 200.
        self.assertEqual(calculate_metric(self.df, "Revenue", "Distinct count"), 4)

    def test_grouped_sum(self):
        result = calculate_metric(self.df, "Revenue", "Sum", "Region")
        self.assertEqual(dict(zip(result["Region"], result["Sum"])), {"North": 100.0, "South": 350.0})

    def test_ratio_handles_zero_denominator(self):
        result = calculate_ratio(self.df, "Profit", "Revenue")
        self.assertAlmostEqual(result, 40.0)

    def test_grouped_ratio_uses_group_totals(self):
        result = calculate_ratio(self.df, "Profit", "Revenue", group_by="Region")
        rates = dict(zip(result["Region"], result["Result"]))
        self.assertAlmostEqual(rates["North"], 40.0)
        self.assertAlmostEqual(rates["South"], 40.0)

    def test_formula_with_spaced_field_names(self):
        result = evaluate_formula(self.df, "`Revenue` - `Total Cost`")
        self.assertEqual(result.tolist(), [40.0, 80.0, 0.0, 60.0])

    def test_formula_division_by_zero_is_null(self):
        result = evaluate_formula(self.df, "Profit / Revenue")
        self.assertTrue(pd.isna(result.iloc[2]))

    def test_formula_rejects_function_calls(self):
        with self.assertRaises(ValueError):
            evaluate_formula(self.df, "__import__('os').system('echo unsafe')")

    def test_formula_rejects_unknown_field(self):
        with self.assertRaises(ValueError):
            evaluate_formula(self.df, "Unknown + 1")

    def test_infinite_values_are_treated_as_missing(self):
        data = self.df.copy()
        data.loc[0, "Revenue"] = float("inf")
        self.assertEqual(calculate_metric(data, "Revenue", "Sum"), 350.0)
        self.assertEqual(calculate_metric(data, "Revenue", "Count"), 3)

    def test_ratio_rejects_non_finite_multiplier(self):
        for multiplier in (float("inf"), float("-inf"), float("nan")):
            with self.assertRaisesRegex(ValueError, "finite number"):
                calculate_ratio(self.df, "Profit", "Revenue", multiplier=multiplier)

    def test_large_business_values(self):
        large = pd.DataFrame({
            "Revenue": [1_250_000_000_000.0, 2_750_000_000_000.0],
            "Profit": [125_000_000_000.0, 550_000_000_000.0],
        })
        self.assertEqual(calculate_metric(large, "Revenue", "Sum"), 4_000_000_000_000.0)
        self.assertAlmostEqual(calculate_ratio(large, "Profit", "Revenue"), 16.875)

    def test_large_row_count_vectorized_calculation(self):
        # Exercise calculations across 100,000 rows, not only toy examples.
        rows = 100_000
        large = pd.DataFrame({
            "Revenue": [1_000_000.0] * rows,
            "Cost": [650_000.0] * rows,
            "Region": ["North", "South"] * (rows // 2),
        })
        self.assertEqual(calculate_metric(large, "Revenue", "Sum"), 100_000_000_000.0)
        self.assertEqual(calculate_metric(large, "Revenue", "Count"), rows)
        self.assertEqual(calculate_metric(large, "Revenue", "Distinct count"), 1)
        self.assertAlmostEqual(calculate_ratio(large, "Cost", "Revenue"), 65.0)
        result = evaluate_formula(large, "Revenue - Cost")
        self.assertEqual(len(result), rows)
        self.assertTrue((result == 350_000.0).all())

    def test_large_grouped_aggregation(self):
        rows = 100_000
        large = pd.DataFrame({
            "Amount": [1_000_000.0] * rows,
            "Segment": ["A", "B"] * (rows // 2),
        })
        result = calculate_metric(large, "Amount", "Sum", "Segment")
        totals = dict(zip(result["Segment"], result["Sum"]))
        self.assertEqual(totals, {"A": 50_000_000_000.0, "B": 50_000_000_000.0})


if __name__ == "__main__":
    unittest.main()
