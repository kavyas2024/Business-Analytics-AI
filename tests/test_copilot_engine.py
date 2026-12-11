import sys
import unittest
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from copilot_engine import build_plan, apply_plan, DataFrameHistory


class CopilotEngineTests(unittest.TestCase):
    def setUp(self):
        self.df = pd.DataFrame({"Revenue": [100, 200, 200, 50], "Cost": [60, 120, 120, 20], "Region": ["N", "S", "S", "N"]})

    def test_create_formula_column_and_preserve_source(self):
        plan = build_plan(self.df, "create_formula_column", target="Profit", formula="Revenue - Cost")
        result, audit = apply_plan(self.df, plan)
        self.assertEqual(result["Profit"].tolist(), [40, 80, 80, 30])
        self.assertNotIn("Profit", self.df.columns)
        self.assertEqual(audit["columns_after"], 4)

    def test_filter_numeric_and_audit(self):
        plan = build_plan(self.df, "filter_numeric", field="Revenue", comparator=">=", value=100)
        result, audit = apply_plan(self.df, plan)
        self.assertEqual(result["Revenue"].tolist(), [100, 200, 200])
        self.assertEqual(audit["rows_changed"], 1)

    def test_sort_is_stable(self):
        plan = build_plan(self.df, "sort_rows", field="Revenue", ascending=False)
        result, _ = apply_plan(self.df, plan)
        self.assertEqual(result["Revenue"].tolist(), [200, 200, 100, 50])
        self.assertEqual(result["Region"].tolist(), ["S", "S", "N", "N"])

    def test_drop_duplicates(self):
        plan = build_plan(self.df, "drop_duplicates")
        result, audit = apply_plan(self.df, plan)
        self.assertEqual(len(result), 3)
        self.assertEqual(audit["rows_changed"], 1)

    def test_rename_rejects_existing_target(self):
        with self.assertRaises(ValueError):
            build_plan(self.df, "rename_column", source="Revenue", target="Cost")

    def test_formula_column_rejects_unknown_field(self):
        with self.assertRaises(ValueError):
            build_plan(self.df, "create_formula_column", target="X", formula="Unknown + 1")

    def test_history_undo_redo_and_branching(self):
        history = DataFrameHistory.start(self.df)
        changed = self.df.assign(Profit=self.df["Revenue"]-self.df["Cost"])
        history.commit(changed)
        self.assertTrue(history.can_undo)
        self.assertNotIn("Profit", history.undo().columns)
        self.assertIn("Profit", history.redo().columns)
        history.undo()
        history.commit(self.df.assign(Tax=1))
        self.assertFalse(history.can_redo)
        self.assertIn("Tax", history.current.columns)

    def test_history_requires_positive_snapshot_limit(self):
        with self.assertRaisesRegex(ValueError, "at least one"):
            DataFrameHistory.start(self.df, max_entries=0)
        with self.assertRaisesRegex(ValueError, "at least one"):
            DataFrameHistory.start(self.df, max_entries=-1)

    def test_history_respects_one_snapshot_limit(self):
        history = DataFrameHistory.start(self.df, max_entries=1)
        history.commit(self.df.assign(Profit=1))
        self.assertEqual(len(history.frames), 1)
        self.assertFalse(history.can_undo)
        self.assertIn("Profit", history.current.columns)

    def test_large_dataframe_filter_and_formula(self):
        rows = 100_000
        large = pd.DataFrame({"Revenue": range(rows), "Cost": [10]*rows})
        plan = build_plan(large, "create_formula_column", target="Profit", formula="Revenue - Cost")
        result, audit = apply_plan(large, plan)
        self.assertEqual(len(result), rows)
        self.assertEqual(result["Profit"].iloc[-1], rows-1-10)
        self.assertEqual(audit["rows_after"], rows)


if __name__ == "__main__":
    unittest.main()
