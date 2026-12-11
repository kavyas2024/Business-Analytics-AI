"""Safe, preview-first spreadsheet transformations for the AI Copilot.

Operations are explicit and deterministic. No generated Python or eval is executed.
"""
from dataclasses import dataclass
from typing import Any
import pandas as pd
from calculation_engine import evaluate_formula


SUPPORTED = {"rename_column", "create_formula_column", "filter_numeric", "sort_rows", "drop_duplicates"}


def build_plan(df: pd.DataFrame, operation: str, **params) -> dict:
    if operation not in SUPPORTED:
        raise ValueError("Unsupported spreadsheet operation.")
    if operation == "rename_column":
        source, target = params.get("source"), str(params.get("target", "")).strip()
        if source not in df.columns:
            raise ValueError("Choose an existing source column.")
        if not target or target in df.columns or target in [c for c in df.columns if c != source]:
            raise ValueError("Enter a non-empty new column name that is not already used.")
        return {"operation": operation, "description": f"Rename column '{source}' to '{target}'.", "affected_rows": 0, "affected_columns": 1, "params": {"source": source, "target": target}}
    if operation == "create_formula_column":
        target, formula = str(params.get("target", "")).strip(), str(params.get("formula", "")).strip()
        if not target or target in df.columns:
            raise ValueError("Enter a new column name that does not already exist.")
        if not formula:
            raise ValueError("Enter a formula.")
        # Evaluate once during planning to validate the formula against this dataset.
        result = evaluate_formula(df, formula)
        if not isinstance(result, pd.Series):
            raise ValueError("A calculated column must use one or more dataset fields.")
        return {"operation": operation, "description": f"Create '{target}' from formula: {formula}.", "affected_rows": len(df), "affected_columns": 1, "params": {"target": target, "formula": formula}}
    if operation == "filter_numeric":
        field, comparator, value = params.get("field"), params.get("comparator"), params.get("value")
        if field not in df.columns or not pd.api.types.is_numeric_dtype(df[field]):
            raise ValueError("Choose an existing numeric column to filter.")
        if comparator not in {">", ">=", "<", "<=", "==", "!="}:
            raise ValueError("Unsupported comparison.")
        try: value = float(value)
        except (TypeError, ValueError): raise ValueError("Filter value must be numeric.")
        operators = {">": df[field] > value, ">=": df[field] >= value, "<": df[field] < value, "<=": df[field] <= value, "==": df[field] == value, "!=": df[field] != value}
        mask = operators[comparator].fillna(False)
        kept = int(mask.sum())
        return {"operation": operation, "description": f"Keep rows where '{field}' {comparator} {value:g} (remove {len(df)-kept:,} rows).", "affected_rows": len(df)-kept, "affected_columns": 0, "params": {"field": field, "comparator": comparator, "value": value}}
    if operation == "sort_rows":
        field, ascending = params.get("field"), bool(params.get("ascending", True))
        if field not in df.columns:
            raise ValueError("Choose an existing column to sort by.")
        return {"operation": operation, "description": f"Sort all {len(df):,} rows by '{field}' ({'ascending' if ascending else 'descending'}).", "affected_rows": len(df), "affected_columns": 0, "params": {"field": field, "ascending": ascending}}
    subset = params.get("subset") or None
    if subset and any(c not in df.columns for c in subset):
        raise ValueError("Duplicate-check columns must exist in the dataset.")
    duplicates = int(df.duplicated(subset=subset).sum())
    return {"operation": operation, "description": f"Remove {duplicates:,} duplicate rows" + (f" using {', '.join(subset)}." if subset else " using all columns."), "affected_rows": duplicates, "affected_columns": 0, "params": {"subset": subset}}


def apply_plan(df: pd.DataFrame, plan: dict) -> tuple[pd.DataFrame, dict]:
    """Apply a validated plan to a copy; never mutate the caller's dataframe."""
    op, p = plan["operation"], plan["params"]
    before_rows, before_cols = len(df), len(df.columns)
    result = df.copy(deep=True)
    if op == "rename_column":
        result = result.rename(columns={p["source"]: p["target"]})
    elif op == "create_formula_column":
        values = evaluate_formula(result, p["formula"])
        result[p["target"]] = values
    elif op == "filter_numeric":
        s = result[p["field"]]
        funcs = {">": lambda: s > p["value"], ">=": lambda: s >= p["value"], "<": lambda: s < p["value"], "<=": lambda: s <= p["value"], "==": lambda: s == p["value"], "!=": lambda: s != p["value"]}
        result = result.loc[funcs[p["comparator"]]().fillna(False)].copy()
    elif op == "sort_rows":
        result = result.sort_values(p["field"], ascending=p["ascending"], kind="stable").copy()
    elif op == "drop_duplicates":
        result = result.drop_duplicates(subset=p["subset"], keep="first").copy()
    audit = {"operation": op, "rows_before": before_rows, "rows_after": len(result), "columns_before": before_cols, "columns_after": len(result.columns), "rows_changed": before_rows-len(result), "columns_changed": len(result.columns)-before_cols}
    return result, audit


@dataclass
class DataFrameHistory:
    """Small in-session undo/redo history with bounded snapshots."""
    frames: list
    index: int = 0
    max_entries: int = 10

    @classmethod
    def start(cls, df: pd.DataFrame, max_entries: int = 10):
        if not isinstance(max_entries, int) or isinstance(max_entries, bool) or max_entries < 1:
            raise ValueError("History must retain at least one snapshot.")
        return cls([df.copy(deep=True)], 0, max_entries)

    @property
    def current(self):
        return self.frames[self.index].copy(deep=True)

    def commit(self, df: pd.DataFrame):
        if not self.frames or self.max_entries < 1:
            raise ValueError("History must retain at least one snapshot.")
        self.frames = self.frames[:self.index+1]
        self.frames.append(df.copy(deep=True))
        if len(self.frames) > self.max_entries:
            self.frames.pop(0)
        self.index = len(self.frames)-1

    def undo(self):
        if self.index > 0: self.index -= 1
        return self.current

    def redo(self):
        if self.index < len(self.frames)-1: self.index += 1
        return self.current

    @property
    def can_undo(self): return self.index > 0

    @property
    def can_redo(self): return self.index < len(self.frames)-1
