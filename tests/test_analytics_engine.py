import sys
import unittest
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from analytics_engine import analyse_dataset, answer_data_question, build_forecast

class AnalyticsEngineTests(unittest.TestCase):
    def setUp(self):
        self.df = pd.DataFrame({
            "Order Date": pd.date_range("2025-01-01", periods=18, freq="MS"),
            "Region": ["North", "South"] * 9,
            "Revenue": [100,80,110,90,120,100,130,110,140,120,150,130,160,140,170,150,180,160],
            "Profit": [20,15,22,17,24,19,26,21,28,23,30,25,32,27,34,29,36,31],
        })
    def test_profile_detects_kpis_and_date(self):
        r=analyse_dataset(self.df)
        self.assertIn("Revenue",[x["field"] for x in r["kpis"]])
        self.assertIn("Order Date",r["dates"])
        self.assertEqual(r["rows"],18)
    def test_group_question_returns_region(self):
        r=analyse_dataset(self.df)
        a=answer_data_question(self.df,"Which region has the highest revenue?",r["numeric"],r["categories"],r["dates"])
        self.assertIn("North",a)
        self.assertIn("highest total Revenue",a)
    def test_forecast_holdout(self):
        r=build_forecast(self.df,"Order Date","Revenue",3)
        self.assertTrue(r["available"])
        self.assertIn("mae",r)
        self.assertEqual(len(r["future"]),3)

    def test_forecast_runs_on_shipped_retail_demo(self):
        demo = pd.read_csv(ROOT / "sample_data" / "retail_sales_sample.csv")
        result = build_forecast(demo, "Order Date", "Revenue", 3)
        self.assertTrue(result["available"], result.get("reason"))
        self.assertEqual(result["frequency"], "MS")
        self.assertEqual(result["history_periods"], 10)
        self.assertEqual(len(result["future"]), 3)

    def test_forecast_aggregates_irregular_dates_monthly(self):
        data = pd.DataFrame({
            "Order Date": pd.to_datetime([
                "2026-01-05","2026-01-18","2026-02-03","2026-02-22",
                "2026-03-04","2026-03-19","2026-04-02","2026-04-21",
                "2026-05-06","2026-05-23","2026-06-09","2026-06-25",
                "2026-07-08","2026-07-21","2026-08-11","2026-08-27",
                "2026-09-03","2026-09-19","2026-10-07","2026-10-23"
            ]),
            "Revenue": list(range(100, 300, 10))
        })
        result = build_forecast(data, "Order Date", "Revenue", 3)
        self.assertTrue(result["available"], result.get("reason"))
        self.assertEqual(result["frequency"], "MS")
        self.assertEqual(result["history_periods"], 10)
        self.assertEqual(len(result["future"]), 3)
        self.assertEqual(result["history"][0], {"period": "2026-01-01", "actual": 210.0})
        self.assertEqual(result["history"][-1]["actual"], 570.0)
    def test_forecast_does_not_fill_empty_calendar_periods_with_zero(self):
        dates = pd.to_datetime([
            "2026-01-03", "2026-01-21", "2026-02-04", "2026-02-18",
            "2026-04-02", "2026-04-19", "2026-05-06", "2026-05-23",
            "2026-07-08", "2026-07-21", "2026-08-11", "2026-08-27",
            "2026-10-03", "2026-10-19", "2026-11-07", "2026-11-23"
        ])
        data = pd.DataFrame({"Order Date": dates, "Revenue": range(100, 260, 10)})
        result = build_forecast(data, "Order Date", "Revenue", 2)
        self.assertTrue(result["available"], result.get("reason"))
        self.assertEqual(result["frequency"], "MS")
        self.assertEqual(result["history_periods"], 8)

    def test_short_forecast_is_withheld(self):
        r=build_forecast(self.df.head(5),"Order Date","Revenue",2)
        self.assertFalse(r["available"])
    def test_forecast_rejects_same_date_and_measure(self):
        r=build_forecast(self.df,"Revenue","Revenue",2)
        self.assertFalse(r["available"])
        self.assertIn("different numeric measure",r["reason"])
    def test_forecast_ignores_infinite_measure_values(self):
        data = self.df.copy()
        data["Revenue"] = data["Revenue"].astype(float)
        data.loc[0, "Revenue"] = float("inf")
        result = build_forecast(data, "Order Date", "Revenue", 2)
        self.assertTrue(result["available"])
        self.assertEqual(result["history_periods"], 17)

    def test_forecast_rejects_non_positive_periods(self):
        for periods in (0, -1):
            result = build_forecast(self.df, "Order Date", "Revenue", periods)
            self.assertFalse(result["available"])
            self.assertIn("positive whole number", result["reason"])

    def test_forecast_rejects_non_integer_periods(self):
        result = build_forecast(self.df, "Order Date", "Revenue", 1.5)
        self.assertFalse(result["available"])

    def test_empty_and_all_null_dataset_profile(self):
        from analytics_engine import build_universal_insights, infer_field_roles
        empty = pd.DataFrame({"Revenue": pd.Series(dtype="float64"),
                              "Region": pd.Series(dtype="object")})
        profile = analyse_dataset(empty)
        self.assertEqual(profile["rows"], 0)
        self.assertEqual(profile["missing"], 0)
        self.assertEqual(build_universal_insights(empty), [])
        self.assertEqual(len(infer_field_roles(empty)), 2)

        all_null = pd.DataFrame({"Revenue": [None, None], "Region": [None, None]})
        profile = analyse_dataset(all_null)
        self.assertEqual(profile["rows"], 2)
        self.assertEqual(profile["numeric"], [])
        self.assertEqual(profile["missing"], 4)

    def test_mixed_numeric_strings_do_not_break_profile(self):
        data = pd.DataFrame({"Revenue": ["10", "not available", "30"],
                             "Region": ["North", "South", "North"]})
        profile = analyse_dataset(data)
        self.assertEqual(profile["rows"], 3)
        self.assertEqual(profile["numeric"], [])
        self.assertEqual(profile["missing"], 0)



    def test_profile_treats_infinite_numeric_values_as_missing_for_statistics(self):
        data = pd.DataFrame({
            "Region": ["North", "South", "East", "West"],
            "Revenue": [100.0, float("inf"), 300.0, float("-inf")],
            "Cost": [20.0, 30.0, 40.0, 50.0],
        })
        profile = analyse_dataset(data)
        revenue = next(item for item in profile["kpis"] if item["field"] == "Revenue")
        self.assertEqual(revenue["total"], 400.0)
        self.assertEqual(revenue["average"], 200.0)
        self.assertEqual(profile["stats"]["Revenue"]["sum"], 400.0)
        self.assertTrue(pd.notna(profile["correlation"]["r"]) if profile["correlation"] else True)

    def test_segment_analysis_ignores_infinite_measure_values(self):
        from analytics_engine import build_segment_analysis
        data = pd.DataFrame({"Region": ["North", "South", "East"],
                             "Revenue": [100.0, float("inf"), 300.0]})
        result = build_segment_analysis(data, "Region", "Revenue")
        self.assertTrue(result["available"])
        self.assertEqual(result["valid_records"], 2)
        self.assertEqual(result["total"], 400.0)

    def test_outlier_flag(self):
        d=self.df.copy()
        d.loc[17,"Revenue"]=5000
        r=analyse_dataset(d)
        self.assertIn("Revenue",[x["field"] for x in r["anomalies"]])


    def test_field_roles_are_schema_agnostic(self):
        data=pd.DataFrame({"Employee ID":[1,2,3,4],"Department":["HR","IT","HR","Finance"],
                           "Hours Worked":[8,7,9,6],"Notes":["a","b","c","d"]})
        roles={item["field"]:item["role"] for item in __import__("analytics_engine").infer_field_roles(data)}
        self.assertEqual(roles["Employee ID"],"identifier")
        self.assertEqual(roles["Department"],"dimension")
        self.assertEqual(roles["Hours Worked"],"measure")
        self.assertEqual(roles["Notes"],"text")

    def test_segment_analysis_reports_totals_and_counts(self):
        from analytics_engine import build_segment_analysis
        data=pd.DataFrame({"Team":["A","A","B"],"Output":[10,20,15]})
        result=build_segment_analysis(data,"Team","Output")
        self.assertTrue(result["available"])
        self.assertEqual(result["segments"][0]["segment"],"A")
        self.assertEqual(result["segments"][0]["total"],30.0)
        self.assertEqual(result["segments"][0]["records"],2)

    def test_universal_insight_flags_missingness_with_evidence(self):
        from analytics_engine import build_universal_insights
        data=pd.DataFrame({"Score":[10,None,20,30],"Group":["A","A","B","B"]})
        insights=build_universal_insights(data)
        self.assertTrue(any(item["kind"]=="data_quality" and "1 of 4" in item["evidence"] for item in insights))

    def test_segment_analysis_rejects_missing_fields(self):
        from analytics_engine import build_segment_analysis
        result=build_segment_analysis(pd.DataFrame({"A":[1]}),"B","A")
        self.assertFalse(result["available"])


if __name__=="__main__":
    unittest.main()
