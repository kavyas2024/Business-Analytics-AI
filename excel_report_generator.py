"""Build a styled Excel analytics workbook from the selected dataset profile."""
from datetime import datetime
from io import BytesIO
import math
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

PALETTES = {
    "Corporate": {"navy": "17243A", "accent": "5367C5", "pale": "EEF1FA", "ink": "263449"},
    "Futuristic": {"navy": "11182A", "accent": "8B7CFF", "pale": "F0EDFF", "ink": "263044"},
    "Executive": {"navy": "242321", "accent": "B79B5B", "pale": "F7F1E4", "ink": "38352F"},
}


def _contrast_font(hex_color):
    """Return a readable black/white font for a solid background colour."""
    value = hex_color.lstrip("#")
    channels = [int(value[i:i+2], 16) / 255 for i in (0, 2, 4)]
    linear = [v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4 for v in channels]
    luminance = 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]
    return "000000" if (luminance + 0.05) / 0.05 >= 4.5 else "FFFFFF"


def _safe_text(value):
    """Keep untrusted text literal in Excel rather than interpreting it as a formula."""
    if value is None:
        return ""
    text = str(value)
    if text.startswith(("=", "+", "-", "@")):
        return "'" + text
    return text


def _excel_value(value):
    if value is None or (isinstance(value, float) and not math.isfinite(value)):
        return None
    if pd.isna(value):
        return None
    if isinstance(value, (pd.Timestamp, datetime)):
        return value.to_pydatetime() if isinstance(value, pd.Timestamp) else value
    if hasattr(value, "item"):
        try:
            value = value.item()
        except (ValueError, TypeError):
            pass
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, str):
        return _safe_text(value)
    if isinstance(value, (str, int, float, bool, datetime)):
        return value
    return _safe_text(value)


def _write_table(ws, headers, rows, table_name, palette):
    ws.append([_safe_text(item) for item in headers])
    for row in rows:
        ws.append([_excel_value(item) for item in row])
    if ws.max_row >= 2 and headers:
        ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
        table = Table(displayName=table_name, ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False,
                                               showLastColumn=False, showRowStripes=True,
                                               showColumnStripes=False)
        ws.add_table(table)
    _style_sheet(ws, palette, has_header=bool(headers))


def _style_sheet(ws, palette, has_header=True):
    navy, accent = palette["navy"], palette["accent"]
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2" if has_header else "A1"
    if has_header and ws.max_row:
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor=navy)
            cell.font = Font(name="Aptos", bold=True, color=_contrast_font(navy), size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 28
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Aptos", color=palette["ink"], size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for column_cells in ws.columns:
        letter = get_column_letter(column_cells[0].column)
        values = [len(str(cell.value)) for cell in column_cells if cell.value is not None]
        width = min(max(max(values, default=10) + 2, 12), 48)
        ws.column_dimensions[letter].width = width
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.outlinePr.summaryBelow = True
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = accent


def create_excel_report(report, summary, source_name, dataframe, title="Business Analytics Report",
                        style="Corporate", include_raw_data=True, dashboard_config=None):
    """Return an in-memory .xlsx workbook containing descriptive evidence and optional raw data."""
    palette = PALETTES.get(style, PALETTES["Corporate"])
    wb = Workbook()
    overview = wb.active
    overview.title = "Executive Summary"
    overview.sheet_view.showGridLines = False
    overview.sheet_view.zoomScale = 90
    overview.merge_cells("A1:F1")
    overview["A1"] = _safe_text(title)
    overview["A1"].font = Font(name="Aptos Display", size=20, bold=True, color=_contrast_font(palette["navy"]))
    overview["A1"].fill = PatternFill("solid", fgColor=palette["navy"])
    overview["A1"].alignment = Alignment(vertical="center")
    overview.row_dimensions[1].height = 38
    overview.merge_cells("A2:F2")
    overview["A2"] = f"Source: {_safe_text(source_name)}"
    overview["A2"].font = Font(name="Aptos", italic=True, color=palette["ink"])
    overview.merge_cells("A3:F3")
    overview["A3"] = "Generated: " + datetime.now().astimezone().strftime("%d %b %Y, %I:%M %p %Z")
    overview["A3"].font = Font(name="Aptos", size=9, color="64748B")
    overview["A5"] = "Executive readout"
    overview["A5"].font = Font(name="Aptos", bold=True, size=13, color=palette["accent"])
    overview.merge_cells("A6:F8")
    overview["A6"] = _safe_text(summary)
    overview["A6"].alignment = Alignment(wrap_text=True, vertical="top")
    overview.row_dimensions[6].height = 42
    metrics = [
        ("Records", int(report.get("rows", len(dataframe)) or 0)),
        ("Fields", int(report.get("cols", len(dataframe.columns)) or 0)),
        ("Missing cells", int(report.get("missing", int(dataframe.isna().sum().sum())) or 0)),
        ("Duplicate rows", int(report.get("duplicates", int(dataframe.duplicated().sum())) or 0)),
    ]
    for col, (label, value) in enumerate(metrics, start=1):
        cell = overview.cell(10, col, label)
        cell.fill = PatternFill("solid", fgColor=palette["pale"])
        cell.font = Font(bold=True, color=palette["navy"])
        val = overview.cell(11, col, value)
        val.font = Font(size=16, bold=True, color=palette["accent"])
        val.number_format = "#,##0"
    overview["A14"] = "Workbook guide"
    overview["A14"].font = Font(bold=True, size=13, color=palette["accent"])
    guide = [
        ("KPI Analysis", "Detected measures and their descriptive totals and averages."),
        ("Data Quality", "Column-level missingness, uniqueness and data types."),
        ("Verified Facts", "Descriptive statements returned by the profiling engine."),
        ("Statistical Flags", "IQR outlier review prompts; these are not confirmed errors."),
        ("Investigation Prompts", "Suggested follow-up checks and their supporting evidence."),
        ("Raw Data", "Original selected dataset values; included only when selected."),
    ]
    for row_num, (sheet, description) in enumerate(guide, start=15):
        overview.cell(row_num, 1, sheet).font = Font(bold=True, color=palette["navy"])
        overview.cell(row_num, 2, description).alignment = Alignment(wrap_text=True, vertical="top")
    overview.column_dimensions["A"].width = 27
    for letter in "BCDEF":
        overview.column_dimensions[letter].width = 22
    overview.freeze_panes = "A5"
    overview.sheet_properties.tabColor = palette["accent"]

    kpi_rows = []
    for item in report.get("kpis") or []:
        if not isinstance(item, dict):
            continue
        kpi_rows.append([item.get("field"), item.get("type"), item.get("total"), item.get("average")])
    ws = wb.create_sheet("KPI Analysis")
    _write_table(ws, ["Measure", "Detected type", "Total", "Average"], kpi_rows, "KPIAnalysis", palette)
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=4):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0.00;[Red]-#,##0.00'

    quality_rows = []
    for column in dataframe.columns:
        series = dataframe[column]
        missing = int(series.isna().sum())
        quality_rows.append([column, str(series.dtype), missing,
                             (missing / len(dataframe)) if len(dataframe) else 0,
                             int(series.nunique(dropna=True)), int(series.notna().sum())])
    ws = wb.create_sheet("Data Quality")
    _write_table(ws, ["Field", "Data type", "Missing values", "Missing %", "Unique values", "Non-missing values"],
                 quality_rows, "DataQuality", palette)
    for cell in ws["D"][1:]:
        cell.number_format = "0.0%"
    if ws.max_row > 1:
        ws.conditional_formatting.add(f"D2:D{ws.max_row}", ColorScaleRule(
            start_type="min", start_color="E2F0D9", mid_type="percentile", mid_value=50,
            mid_color="FFF2CC", end_type="max", end_color="F4CCCC"))

    facts = [[fact] for fact in (report.get("facts") or [])]
    ws = wb.create_sheet("Verified Facts")
    _write_table(ws, ["Descriptive fact"], facts, "VerifiedFacts", palette)

    anomaly_rows = []
    for item in report.get("anomalies") or []:
        if isinstance(item, dict):
            anomaly_rows.append([item.get("field"), item.get("count"), item.get("share"),
                                 item.get("lower"), item.get("upper"),
                                 "Review prompt only — not a confirmed error or cause"])
    ws = wb.create_sheet("Statistical Flags")
    _write_table(ws, ["Field", "Flagged values", "Share of records", "Lower IQR fence",
                      "Upper IQR fence", "Interpretation"], anomaly_rows, "StatisticalFlags", palette)
    for cell in ws["C"][1:]:
        cell.number_format = "0.0%"
    for col in ("D", "E"):
        for cell in ws[f"{col}"][1:]:
            if isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0.00;[Red]-#,##0.00'

    suggestion_rows = []
    for item in report.get("suggestions") or []:
        if isinstance(item, dict):
            suggestion_rows.append([item.get("title"), item.get("detail"), item.get("evidence")])
    ws = wb.create_sheet("Investigation Prompts")
    _write_table(ws, ["Suggested investigation", "Detail", "Supporting evidence"],
                 suggestion_rows, "InvestigationPrompts", palette)

    if include_raw_data:
        ws = wb.create_sheet("Raw Data")
        headers = [_safe_text(column) for column in dataframe.columns]
        for row in dataframe.itertuples(index=False, name=None):
            ws.append([_excel_value(value) for value in row])
        if headers:
            ws.insert_rows(1)
            for index, header in enumerate(headers, start=1):
                ws.cell(1, index, header)
            if ws.max_row >= 2:
                ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
                table = Table(displayName="RawDataset", ref=ref)
                table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True,
                                                       showColumnStripes=False)
                ws.add_table(table)
        _style_sheet(ws, palette, has_header=bool(headers))
        ws.freeze_panes = "A2"
    else:
        overview["A22"] = "Raw data sheet omitted by user selection."
        overview["A22"].font = Font(italic=True, color="64748B")

    # Add a compact KPI chart when finite totals are available.
    chart_rows = []
    for item in (report.get("kpis") or []):
        if isinstance(item, dict):
            try:
                value = float(item.get("total"))
            except (TypeError, ValueError):
                continue
            if math.isfinite(value):
                chart_rows.append([_safe_text(item.get("field")), value])
    if chart_rows:
        overview["H1"] = "Measure"
        overview["I1"] = "Total"
        for row_num, row in enumerate(chart_rows[:10], start=2):
            overview.cell(row_num, 8, row[0])
            overview.cell(row_num, 9, row[1])
            overview.cell(row_num, 9).number_format = '#,##0.00;[Red]-#,##0.00'
        chart = BarChart()
        chart.type = "bar"
        chart.style = 10
        chart.title = "Detected KPI totals"
        chart.y_axis.title = "Measure"
        chart.x_axis.title = "Total"
        chart.height = 7
        chart.width = 13
        chart.add_data(Reference(overview, min_col=9, min_row=1, max_row=min(len(chart_rows), 10) + 1), titles_from_data=True)
        chart.set_categories(Reference(overview, min_col=8, min_row=2, max_row=min(len(chart_rows), 10) + 1))
        overview.add_chart(chart, "H12")
        overview.column_dimensions["H"].width = 24
        overview.column_dimensions["I"].width = 18
    # Optional user-configured dashboard chart; values are aggregated from the selected dataset.
    if isinstance(dashboard_config, dict):
        dimension = dashboard_config.get("dimension")
        measure = dashboard_config.get("measure")
        aggregation = dashboard_config.get("aggregation", "Sum")
        chart_kind = dashboard_config.get("chart_type", "Bar")
        if dimension in dataframe.columns and (measure in dataframe.columns or aggregation == "Count"):
            values = dataframe[[dimension] + ([measure] if measure in dataframe.columns else [])].copy()
            if measure in values.columns:
                values[measure] = pd.to_numeric(values[measure], errors="coerce")
            grouped = values.groupby(dimension, dropna=False)[measure].agg(
                "sum" if aggregation == "Sum" else "mean" if aggregation == "Average" else "count"
            ) if measure in values.columns else values.groupby(dimension, dropna=False).size()
            grouped = grouped.replace([float("inf"), float("-inf")], pd.NA).dropna().sort_values(ascending=False).head(20)
            if not grouped.empty:
                dashboard = wb.create_sheet("Interactive Dashboard", 0)
                dashboard.sheet_view.showGridLines = False
                dashboard.merge_cells("A1:F1")
                dashboard["A1"] = "Interactive Analytics Dashboard"
                dashboard["A1"].font = Font(name="Aptos Display", size=20, bold=True, color=_contrast_font(palette["navy"]))
                dashboard["A1"].fill = PatternFill("solid", fgColor=palette["navy"])
                dashboard["A3"] = "Dimension"
                dashboard["B3"] = _safe_text(dimension)
                dashboard["A4"] = "Measure"
                dashboard["B4"] = _safe_text(measure if aggregation != "Count" else "Record count")
                dashboard["A5"] = "Aggregation"
                dashboard["B5"] = aggregation
                dashboard["A6"] = "Chart type"
                dashboard["B6"] = chart_kind
                dashboard["A8"] = _safe_text(dimension)
                dashboard["B8"] = f"{aggregation} · {_safe_text(measure) if measure else 'Records'}"
                for cell in dashboard[8]:
                    cell.fill = PatternFill("solid", fgColor=palette["navy"])
                    cell.font = Font(bold=True, color="FFFFFF")
                for row_num, (label, value) in enumerate(grouped.items(), start=9):
                    dashboard.cell(row_num, 1, _safe_text(label))
                    dashboard.cell(row_num, 2, float(value))
                    dashboard.cell(row_num, 2).number_format = "#,##0.00;[Red]-#,##0.00"
                if chart_kind == "Line":
                    chart = LineChart()
                elif chart_kind == "Pie":
                    chart = PieChart()
                else:
                    chart = BarChart()
                    chart.type = "bar"
                chart.title = f"{aggregation} by {dimension}"
                chart.height = 9
                chart.width = 17
                chart.add_data(Reference(dashboard, min_col=2, min_row=8, max_row=8 + len(grouped)), titles_from_data=True)
                chart.set_categories(Reference(dashboard, min_col=1, min_row=9, max_row=8 + len(grouped)))
                dashboard.add_chart(chart, "D3")
                dashboard.column_dimensions["A"].width = 28
                dashboard.column_dimensions["B"].width = 22
                dashboard.freeze_panes = "A9"
                dashboard.sheet_properties.tabColor = palette["accent"]

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
