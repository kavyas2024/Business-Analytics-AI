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
        self.assertEqual(calculate_metric(self.df, "Revenue", "Distinct count"), 3)

    def test_grouped_sum(self):
        result = calculate_metric(self.df, "Revenue", "Sum", "Region")
        self.assertEqual(dict(zip(result["Region"], result["Sum"])), {"North": 100.0, "South": 350.0})

    def test_ratio_handles_zero_denominator(self):
        result = calculate_ratio(self.df, "Profit", "Revenue")
        self.assertAlmostEqual(result.iloc[0], 40.0)
        self.assertTrue(pd.isna(result.iloc[2]))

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


if __name__ == "__main__":
    unittest.main()
