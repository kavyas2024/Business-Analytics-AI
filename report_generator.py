"""Create a polished, evidence-led PDF report from the analytics profile."""
from datetime import datetime
from io import BytesIO
import math
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import BaseDocTemplate, Frame, PageTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether, Flowable

PALETTES = {
    "Corporate": {"ink": "#17243A", "accent": "#5367C5", "muted": "#64748B", "paper": "#F4F6FB"},
    "Futuristic": {"ink": "#F4F7FF", "accent": "#8B7CFF", "muted": "#A8B3CC", "paper": "#11182A"},
    "Executive": {"ink": "#242321", "accent": "#B79B5B", "muted": "#77736B", "paper": "#F7F4EC"},
}



class MeasureBarChart(Flowable):
    """Compact vector chart for the largest absolute measure totals."""
    def __init__(self, stats, accent, ink, muted, width=470, row_height=23):
        super().__init__()
        self.width = width
        self.row_height = row_height
        self.accent, self.ink, self.muted = accent, ink, muted
        values = []
        for name, item in (stats or {}).items():
            if not isinstance(item, dict):
                continue
            try:
                value = float(item.get("sum"))
            except (TypeError, ValueError):
                continue
            if math.isfinite(value):
                values.append((str(name), value))
        self.values = sorted(values, key=lambda item: abs(item[1]), reverse=True)[:6]
        self.height = max(38, len(self.values) * row_height + 12)

    def draw(self):
        if not self.values:
            return
        canvas = self.canv
        label_width, value_width = 118, 76
        plot_left = label_width
        plot_width = self.width - label_width - value_width - 8
        baseline = plot_left + plot_width / 2
        max_abs = max(abs(value) for _, value in self.values) or 1
        canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
        canvas.setLineWidth(0.6)
        canvas.line(baseline, 4, baseline, self.height - 5)
        for index, (name, value) in enumerate(self.values):
            y = self.height - (index + 1) * self.row_height + 5
            canvas.setFont("Helvetica", 7.5)
            canvas.setFillColor(self.ink)
            label = name if len(name) <= 20 else name[:18] + "…"
            canvas.drawString(0, y + 3, label)
            bar_width = abs(value) / max_abs * (plot_width / 2 - 3)
            canvas.setFillColor(self.accent)
            x = baseline if value >= 0 else baseline - bar_width
            canvas.roundRect(x, y, max(1, bar_width), 10, 2, stroke=0, fill=1)
            canvas.setFillColor(self.muted)
            canvas.setFont("Helvetica", 7)
            formatted = f"{value:,.2f}"
            canvas.drawRightString(self.width, y + 2, formatted)


def _safe(value):
    return escape(str(value if value is not None else "—")).replace("\n", "<br/>")


def create_pdf_report(report, summary, source_name, title="Business Analytics Report", style="Corporate"):
    """Return a PDF containing executive context, descriptive evidence and review prompts."""
    palette = PALETTES.get(style, PALETTES["Corporate"])
    ink, accent, muted, paper = (colors.HexColor(palette[key]) for key in ("ink", "accent", "muted", "paper"))
    def contrast_text(color):
        rgb = [channel / 255 for channel in color.rgb()]
        linear = [v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4 for v in rgb]
        luminance = 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]
        return colors.black if (luminance + 0.05) / 0.05 >= 4.5 else colors.white
    accent_text = contrast_text(accent)
    buffer = BytesIO()

    class ReportDocTemplate(BaseDocTemplate):
        def __init__(self, stream):
            super().__init__(stream, pagesize=A4, rightMargin=18*mm, leftMargin=18*mm,
                             topMargin=22*mm, bottomMargin=18*mm, title=title,
                             author="Business Analytics AI")
            frame = Frame(self.leftMargin, self.bottomMargin, self.width, self.height,
                          id="normal", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
            self.addPageTemplates([PageTemplate(id="report", frames=frame, onPage=self.decorate)])

        def decorate(self, canvas, doc):
            canvas.saveState()
            width, height = A4
            canvas.setFillColor(paper)
            canvas.rect(0, height-7*mm, width, 7*mm, stroke=0, fill=1)
            canvas.setFillColor(accent)
            canvas.rect(0, height-7*mm, width*0.28, 7*mm, stroke=0, fill=1)
            canvas.setStrokeColor(colors.HexColor("#D9DEE8"))
            canvas.line(18*mm, 14*mm, width-18*mm, 14*mm)
            canvas.setFont("Helvetica", 8)
            canvas.setFillColor(muted)
            canvas.drawString(18*mm, 9*mm, "BUSINESS ANALYTICS AI  /  DECISION REPORT")
            canvas.drawRightString(width-18*mm, 9*mm, f"Page {doc.page}")
            canvas.restoreState()

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="CoverTitle", parent=styles["Title"], fontName="Helvetica-Bold",
                              fontSize=25, leading=30, textColor=ink, alignment=TA_LEFT, spaceAfter=8))
    styles.add(ParagraphStyle(name="Section", parent=styles["Heading2"], fontName="Helvetica-Bold",
                              fontSize=13, leading=17, textColor=accent, spaceBefore=13, spaceAfter=7))
    styles.add(ParagraphStyle(name="BodyCustom", parent=styles["BodyText"], fontName="Helvetica",
                              fontSize=9, leading=14, textColor=ink, spaceAfter=6))
    styles.add(ParagraphStyle(name="SmallCustom", parent=styles["BodyText"], fontName="Helvetica",
                              fontSize=8, leading=11, textColor=muted))
    styles.add(ParagraphStyle(name="CardCustom", parent=styles["BodyText"], fontName="Helvetica",
                              fontSize=9, leading=16, textColor=ink))

    story = [Spacer(1, 12*mm), Paragraph(_safe(title), styles["CoverTitle"]),
             Paragraph("Source: " + _safe(source_name), styles["BodyCustom"]),
             Paragraph("Generated: " + datetime.now().astimezone().strftime("%d %b %Y, %I:%M %p %Z"),
                       styles["SmallCustom"]), Spacer(1, 7*mm)]

    metrics = [("Records", int(report.get("rows", 0))), ("Fields", int(report.get("cols", 0))),
               ("Missing cells", int(report.get("missing", 0))), ("Duplicate rows", int(report.get("duplicates", 0)))]
    card_cells = [[Paragraph(f"<b>{label}</b><br/><font size='17'>{value:,}</font>", styles["CardCustom"])
                   for label, value in metrics]]
    cards = Table(card_cells, colWidths=[43.5*mm]*4)
    cards.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), paper), ("BOX", (0,0), (-1,-1), 0.6, colors.HexColor("#D9DEE8")),
        ("INNERGRID", (0,0), (-1,-1), 0.4, colors.HexColor("#D9DEE8")), ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("LEFTPADDING", (0,0), (-1,-1), 9), ("RIGHTPADDING", (0,0), (-1,-1), 7),
        ("TOPPADDING", (0,0), (-1,-1), 10), ("BOTTOMPADDING", (0,0), (-1,-1), 10),
    ]))
    story.append(cards)

    def heading(label):
        story.append(Paragraph(_safe(label), styles["Section"]))

    heading("Executive readout")
    story.append(Paragraph(_safe(summary), styles["BodyCustom"]))

    kpis = report.get("kpis") or []
    if kpis:
        heading("Detected business measures")
        rows = [["Measure", "Detected type", "Total", "Average"]]
        for item in kpis[:10]:
            rows.append([_safe(item.get("field", "")), _safe(item.get("type", "")),
                         f"{item.get('total', 0):,.2f}", f"{item.get('average', 0):,.2f}"])
        table = Table(rows, colWidths=[60*mm, 35*mm, 38*mm, 38*mm], repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), accent), ("TEXTCOLOR", (0,0), (-1,0), accent_text),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"), ("FONTNAME", (0,1), (-1,-1), "Helvetica"),
            ("FONTSIZE", (0,0), (-1,-1), 8), ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#D9DEE8")),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [paper, paper]), ("TEXTCOLOR", (0,1), (-1,-1), ink), ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 7), ("TOPPADDING", (0,0), (-1,-1), 6),
            ("BOTTOMPADDING", (0,0), (-1,-1), 6),
        ]))
        story.append(table)

    stats = report.get("stats") or {}
    if stats:
        heading("Measure totals at a glance")
        story.append(Paragraph("Largest absolute totals across detected numeric fields. Bars are scaled relative to the largest displayed absolute total.", styles["SmallCustom"]))
        story.append(MeasureBarChart(stats, accent, ink, muted))
        story.append(Spacer(1, 4))

    heading("Verified data facts")
    facts = report.get("facts") or []
    if facts:
        story.extend(Paragraph("• " + _safe(fact), styles["BodyCustom"]) for fact in facts[:18])
    else:
        story.append(Paragraph("No additional verified facts were returned by the profiling engine.", styles["BodyCustom"]))

    heading("Statistical review flags")
    anomalies = report.get("anomalies") or []
    if anomalies:
        for item in anomalies[:12]:
            line = (f"{item.get('field')}: {item.get('count')} values ({item.get('share', 0):.1%}) "
                    f"outside the 1.5×IQR range. Fence: {item.get('lower', 0):,.2f} to {item.get('upper', 0):,.2f}.")
            story.append(Paragraph("• " + _safe(line), styles["BodyCustom"]))
    else:
        story.append(Paragraph("No eligible IQR outlier flags were detected.", styles["BodyCustom"]))

    heading("Recommended investigations")
    suggestions = report.get("suggestions") or []
    if suggestions:
        for item in suggestions[:10]:
            story.append(KeepTogether([
                Paragraph("<b>" + _safe(item.get("title", "Investigation")) + "</b>", styles["BodyCustom"]),
                Paragraph(_safe(item.get("detail", "")), styles["BodyCustom"]),
                Paragraph("Evidence: " + _safe(item.get("evidence", "")), styles["SmallCustom"]),
                Spacer(1, 3),
            ]))
    else:
        story.append(Paragraph("No additional investigation prompts were generated.", styles["BodyCustom"]))

    heading("Methodology and limitations")
    limitations = [
        "Descriptive facts are calculated from the selected dataset; confirm field definitions and units.",
        "Detected KPI labels are heuristic matches and should be reviewed by a domain owner.",
        "IQR outliers are statistical flags, not confirmed errors, fraud, or exceptional performance.",
        "Correlations do not establish causation. Recommendations are investigation prompts, not causal explanations.",
        "Forecasts, where shown in the dashboard, are exploratory baselines and are not included as guaranteed outcomes.",
    ]
    story.extend(Paragraph("• " + _safe(note), styles["BodyCustom"]) for note in limitations)
    ReportDocTemplate(buffer).build(story)
    return buffer.getvalue()
