"""Conservative header mapping and formatting-preserving Excel template fill."""
from io import BytesIO
import re
import pandas as pd
from openpyxl import load_workbook
from copy import copy
from openpyxl.formula.translate import Translator

ALIASES = {
    "revenue": {"sales", "turnover", "gmv", "sales amount"},
    "customer": {"client", "customer name", "client name"},
    "date": {"order date", "transaction date", "invoice date"},
    "quantity": {"qty", "units", "unit count"},
    "profit": {"net profit", "gross profit"},
    "email": {"e mail", "email address"},
}

def normalize_field(value):
    return re.sub(r"[^a-z0-9]+", " ", str(value).strip().casefold()).strip()

def suggest_mapping(source_columns, target_columns):
    """Map only unique exact/known-alias matches; leave uncertain targets unmapped."""
    normalized_sources = {}
    for source in source_columns:
        normalized_sources.setdefault(normalize_field(source), []).append(source)
    result = {}
    for target in target_columns:
        key = normalize_field(target)
        candidates = list(normalized_sources.get(key, []))
        for canonical, aliases in ALIASES.items():
            group = {normalize_field(canonical), *(normalize_field(a) for a in aliases)}
            if key in group:
                for alias in group:
                    candidates.extend(normalized_sources.get(alias, []))
        candidates = list(dict.fromkeys(candidates))
        result[target] = candidates[0] if len(candidates) == 1 else None
    return result

def template_headers(workbook_bytes, sheet_name, header_row=1):
    wb = load_workbook(BytesIO(workbook_bytes), read_only=True, data_only=False)
    if sheet_name not in wb.sheetnames:
        raise ValueError("Selected worksheet was not found.")
    ws = wb[sheet_name]
    if header_row < 1:
        raise ValueError("Header row must be a positive row number.")
    headers = [ws.cell(header_row, col).value for col in range(1, ws.max_column + 1)]
    visible = [(col + 1, str(value).strip()) for col, value in enumerate(headers)
               if value is not None and str(value).strip()]
    normalized = [normalize_field(name) for _, name in visible]
    if len(normalized) != len(set(normalized)):
        raise ValueError("Template contains duplicate or ambiguous field headers on the selected row.")
    return visible

def fill_template(workbook_bytes, sheet_name, header_row, start_row, source_df, mapping):
    """Write mapped values to blank target cells, preserving existing styles/formulas."""
    if header_row < 1 or start_row <= header_row:
        raise ValueError("Data start row must be below the header row.")
    wb = load_workbook(BytesIO(workbook_bytes), data_only=False)
    if sheet_name not in wb.sheetnames:
        raise ValueError("Selected worksheet was not found.")
    ws = wb[sheet_name]
    written, skipped_formulas, unmapped = [], [], []
    for target, source in mapping.items():
        if not source or source not in source_df.columns:
            unmapped.append(target)
            continue
        col = next((c for c in range(1, ws.max_column + 1)
                    if normalize_field(ws.cell(header_row, c).value or "") == normalize_field(target)), None)
        if col is None:
            unmapped.append(target)
            continue
        written.append(target)
        for offset, value in enumerate(source_df[source].tolist()):
            cell = ws.cell(start_row + offset, col)
            if isinstance(cell.value, str) and cell.value.startswith("="):
                skipped_formulas.append(cell.coordinate)
                continue
            if cell.value is not None:
                # Never silently overwrite populated template cells.
                raise ValueError(f"Target cell {cell.coordinate} already contains data. Choose a blank data area.")
            if offset > 0:
                style_source = ws.cell(start_row, col)
                if style_source.has_style and not cell.has_style:
                    cell._style = copy(style_source._style)
                    if style_source.number_format:
                        cell.number_format = style_source.number_format
            if pd.isna(value):
                cell.value = None
            elif hasattr(value, "to_pydatetime"):
                cell.value = value.to_pydatetime()
            else:
                safe_value = value.item() if hasattr(value, "item") else value
                # Prevent untrusted CSV/Excel text from becoming an executable formula.
                if isinstance(safe_value, str):
                    probe = safe_value.lstrip()
                    if probe.startswith(("=", "+", "@")):
                        safe_value = "'" + safe_value
                    elif probe.startswith("-"):
                        try:
                            float(probe)
                        except ValueError:
                            safe_value = "'" + safe_value
                cell.value = safe_value
    output = BytesIO()
    wb.save(output)
    return output.getvalue(), {"written_fields": written, "unmapped_fields": unmapped,
                               "formula_cells_preserved": skipped_formulas,
                               "rows_written": len(source_df)}
