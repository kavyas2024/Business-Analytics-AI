from io import BytesIO
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
import pandas as pd
import numpy as np

PALETTES={"Corporate":((246,248,252),(25,38,63),(65,91,190)),
          "Futuristic":((10,14,30),(244,247,255),(139,124,255)),
          "Executive":((17,18,20),(246,242,231),(215,194,138))}
def _contrast_rgb(rgb):
    """Choose black or white text for readable contrast on a solid colour."""
    channels = [value / 255 for value in rgb]
    linear = [v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4 for v in channels]
    luminance = 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]
    return RGBColor(0, 0, 0) if (luminance + 0.05) / 0.05 >= 4.5 else RGBColor(255, 255, 255)


def create_pitch_deck(report,summary,df,title,style):
    prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
    bg,fg,accent=PALETTES[style]
    accent_text = _contrast_rgb(accent)
    def slide(head,body=None):
        s=prs.slides.add_slide(prs.slide_layouts[6]); s.background.fill.solid(); s.background.fill.fore_color.rgb=RGBColor(*bg)
        box=s.shapes.add_textbox(Inches(.7),Inches(.55),Inches(12),Inches(.7))
        p=box.text_frame.paragraphs[0]; p.text=head; p.font.size=Pt(24); p.font.bold=True; p.font.color.rgb=accent_text
        if body:
            box=s.shapes.add_textbox(Inches(.9),Inches(1.55),Inches(11.5),Inches(5.2))
            tf=box.text_frame; tf.word_wrap=True
            for i,line in enumerate(body):
                p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
                p.text="• "+str(line); p.font.size=Pt(17); p.font.color.rgb=RGBColor(*fg); p.space_after=Pt(13)
        return s
    s=prs.slides.add_slide(prs.slide_layouts[6]); s.background.fill.solid(); s.background.fill.fore_color.rgb=RGBColor(*bg)
    box=s.shapes.add_textbox(Inches(.8),Inches(2),Inches(11.8),Inches(2))
    p=box.text_frame.paragraphs[0]; p.text=title; p.font.size=Pt(34); p.font.bold=True; p.font.color.rgb=RGBColor(*fg)
    slide("Executive summary",[summary])
    slide("Dataset snapshot",[f"{report['rows']:,} records",f"{report['cols']:,} fields",f"{report['missing']:,} missing cells",f"{report['duplicates']:,} duplicate rows"])
    if report.get("kpis"):
        slide("Detected business measures",[f"{k['field']} ({k['type']}): total {k['total']:,.2f}; average {k['average']:,.2f}" for k in report["kpis"][:6]])
    for start in range(0,len(report["facts"]),5): slide("Verified data facts",report["facts"][start:start+5])
    if report.get("anomalies"):
        slide("Statistical outlier flags",[f"{a['field']}: {a['count']} values ({a['share']:.1%}) outside the 1.5×IQR fence; validate source records and context." for a in report["anomalies"][:6]])
    if report.get("categories") and report.get("numeric"):
        cat=report["categories"][0]
        val=report["likely"] if report.get("likely") in report["numeric"] else report["numeric"][0]
        if cat in df.columns and val in df.columns:
            chart_frame=df[[cat, val]].copy()
            chart_frame[val]=pd.to_numeric(chart_frame[val], errors="coerce").replace([np.inf, -np.inf], np.nan)
            grouped=chart_frame.groupby(cat, dropna=False)[val].sum(min_count=1)
            grouped=grouped.replace([np.inf, -np.inf], np.nan).dropna()
            grouped=grouped.sort_values(ascending=False).head(8)
            if not grouped.empty and np.isfinite(grouped.to_numpy(dtype=float)).all():
                s=slide(f"{val} by {cat}")
                chart_data=CategoryChartData()
                chart_data.categories=[str(x) for x in grouped.index]
                chart_data.add_series(val, [float(x) for x in grouped.values])
                s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(11), Inches(5), chart_data)
    slide("Recommended investigations",[f"{x['title']}: {x['detail']} Evidence: {x['evidence']}" for x in report["suggestions"][:6]])
    slide("Methodology & limitations",["Descriptive facts are calculated directly from the uploaded dataset.",
          "KPI labels are heuristic matches based on column names; confirm field definitions and units.",
          "IQR outliers are statistical flags, not confirmed errors, fraud or business anomalies.",
          "Forecasting is an exploratory linear baseline and must be checked against domain knowledge.",
          "Correlation does not prove causation. Validate context before making decisions."])
    out=BytesIO(); prs.save(out); return out.getvalue()