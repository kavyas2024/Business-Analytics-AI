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
    def test_short_forecast_is_withheld(self):
        r=build_forecast(self.df.head(5),"Order Date","Revenue",2)
        self.assertFalse(r["available"])
    def test_forecast_rejects_same_date_and_measure(self):
        r=build_forecast(self.df,"Revenue","Revenue",2)
        self.assertFalse(r["available"])
        self.assertIn("different numeric measure",r["reason"])
    def test_outlier_flag(self):
        d=self.df.copy()
        d.loc[17,"Revenue"]=5000
        r=analyse_dataset(d)
        self.assertIn("Revenue",[x["field"] for x in r["anomalies"]])

if __name__=="__main__":
    unittest.main()
