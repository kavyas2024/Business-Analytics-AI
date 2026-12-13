import unittest
from io import BytesIO
import pandas as pd
from pptx import Presentation
from deck_generator import create_pitch_deck

class DeckGeneratorTests(unittest.TestCase):
    def setUp(self):
        self.report = {"rows":4,"cols":2,"missing":0,"duplicates":0,"kpis":[],
          "facts":["Revenue increased in the sample."],"anomalies":[],
          "categories":["Region"],"numeric":["Revenue"],"likely":"Revenue","suggestions":[]}
        self.summary = "A compact sample summary."
        self.df = pd.DataFrame({"Region":["North","South","North","West"],
                                "Revenue":[100.0,200.0,150.0,75.0]})

    def test_generates_valid_presentation_with_chart(self):
        payload=create_pitch_deck(self.report,self.summary,self.df,"Test report","Corporate")
        prs=Presentation(BytesIO(payload))
        self.assertGreaterEqual(len(prs.slides),5)
        self.assertTrue(any(shape.has_chart for slide in prs.slides for shape in slide.shapes))

    def test_non_finite_values_do_not_break_chart_generation(self):
        data=self.df.copy()
        data["Revenue"]=data["Revenue"].astype(float)
        data.loc[0,"Revenue"]=float("inf")
        data.loc[1,"Revenue"]=float("-inf")
        prs=Presentation(BytesIO(create_pitch_deck(self.report,self.summary,data,"Test report","Futuristic")))
        self.assertTrue(prs.slides)

    def test_all_non_finite_values_skip_chart(self):
        data=self.df.copy()
        data["Revenue"]=float("inf")
        prs=Presentation(BytesIO(create_pitch_deck(self.report,self.summary,data,"Test report","Executive")))
        self.assertFalse(any(shape.has_chart for slide in prs.slides for shape in slide.shapes))
