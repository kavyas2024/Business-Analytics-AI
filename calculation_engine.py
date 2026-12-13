"""Deterministic, safe calculation engine for business datasets.

No eval/exec or model-generated arithmetic is used. Custom formulas are parsed
with a strict AST allow-list and evaluated against actual dataframe columns.
"""
import ast
import re
import numpy as np
import pandas as pd

AGGREGATIONS = {
    "Sum": "sum", "Average": "mean", "Median": "median",
    "Minimum": "min", "Maximum": "max", "Count": "count",
    "Distinct count": "nunique", "Standard deviation": "std",
    "Variance": "var",
}
_BINARY = {
    ast.Add: lambda a, b: a + b,
    ast.Sub: lambda a, b: a - b,
    ast.Mult: lambda a, b: a * b,
    ast.Div: lambda a, b: a / b,
    ast.Pow: lambda a, b: a ** b,
    ast.Mod: lambda a, b: a % b,
}
_UNARY = {ast.UAdd: lambda x: x, ast.USub: lambda x: -x}

def _numeric_series(df, field):
    if field not in df.columns:
        raise ValueError(f"Field not found: {field}")
    values = pd.to_numeric(df[field], errors="coerce").replace([np.inf, -np.inf], np.nan)
    if values.notna().sum() == 0:
        raise ValueError(f"Field '{field}' has no usable numeric values.")
    return values

def calculate_metric(df, field, operation="Sum", group_by=None):
    """Calculate a descriptive metric, optionally grouped by a category."""
    if operation not in AGGREGATIONS:
        raise ValueError("Unsupported aggregation.")
    values = _numeric_series(df, field)
    work = pd.DataFrame({"_value": values})
    if group_by:
        if group_by not in df.columns:
            raise ValueError(f"Grouping field not found: {group_by}")
        work["_group"] = df[group_by]
        result = work.groupby("_group", dropna=False)["_value"].agg(AGGREGATIONS[operation])
        return result.rename(operation).reset_index().rename(columns={"_group": group_by})
    method = AGGREGATIONS[operation]
    if method == "nunique":
        return int(values.nunique(dropna=True))
    if method == "count":
        return int(values.count())
    result = getattr(values, method)()
    return float(result) if pd.notna(result) else None

def calculate_ratio(df, numerator, denominator, multiplier=100.0, group_by=None):
    """Compute a ratio with explicit zero-denominator handling."""
    top = _numeric_series(df, numerator)
    bottom = _numeric_series(df, denominator)
    try:
        multiplier = float(multiplier)
    except (TypeError, ValueError):
        raise ValueError("Scale multiplier must be a finite number.")
    if not np.isfinite(multiplier):
        raise ValueError("Scale multiplier must be a finite number.")
    if group_by:
        if group_by not in df.columns:
            raise ValueError(f"Grouping field not found: {group_by}")
        work = pd.DataFrame({"_top": top, "_bottom": bottom, "_group": df[group_by]})
        grouped = work.groupby("_group", dropna=False)[["_top", "_bottom"]].sum(min_count=1)
        result = (grouped["_top"] / grouped["_bottom"].replace(0, np.nan)) * multiplier
        return result.rename("Result").reset_index().rename(columns={"_group": group_by})
    denominator_total = bottom.sum(min_count=1)
    numerator_total = top.sum(min_count=1)
    if pd.isna(denominator_total) or denominator_total == 0 or pd.isna(numerator_total):
        return None
    return float((numerator_total / denominator_total) * float(multiplier))

def evaluate_formula(df, expression):
    """Evaluate arithmetic over fields; use backticks for field names with spaces.

    Supported: +, -, *, /, **, %, unary +/- and numeric constants.
    No function calls, attributes, indexing, imports, or arbitrary Python.
    """
    if not isinstance(expression, str) or not expression.strip():
        raise ValueError("Enter a formula first.")
    fields = {}
    def replace_field(match):
        name = match.group(1).strip()
        if name not in df.columns:
            raise ValueError(f"Unknown field in formula: {name}")
        token = f"FIELD_{len(fields)}"
        fields[token] = name
        return token
    prepared = re.sub(r"`([^\`]+)`", replace_field, expression)
    try:
        tree = ast.parse(prepared, mode="eval")
    except SyntaxError as exc:
        raise ValueError("Formula syntax is invalid. Use field names and arithmetic operators only.") from exc

    def visit(node):
        if isinstance(node, ast.Expression):
            return visit(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
            return node.value
        if isinstance(node, ast.Name):
            field = fields.get(node.id, node.id)
            if field not in df.columns:
                raise ValueError(f"Unknown field '{field}'. Use backticks around names containing spaces.")
            return _numeric_series(df, field)
        if isinstance(node, ast.BinOp) and type(node.op) in _BINARY:
            left, right = visit(node.left), visit(node.right)
            if isinstance(node.op, ast.Pow) and (not np.isscalar(right) or abs(right) > 8):
                raise ValueError("Exponent must be a numeric constant between -8 and 8.")
            with np.errstate(divide="ignore", invalid="ignore", over="ignore"):
                result = _BINARY[type(node.op)](left, right)
            if isinstance(result, (pd.Series, np.ndarray)):
                result = pd.Series(result, index=df.index).replace([np.inf, -np.inf], np.nan)
            elif not np.isfinite(result):
                raise ValueError("The formula produced a non-finite result.")
            return result
        if isinstance(node, ast.UnaryOp) and type(node.op) in _UNARY:
            return _UNARY[type(node.op)](visit(node.operand))
        raise ValueError("Unsupported formula element. Only arithmetic with dataset fields is allowed.")

    result = visit(tree)
    if isinstance(result, pd.Series):
        return result.rename("Calculated result")
    return float(result)

def formula_preview(df, expression, limit=10):
    result = evaluate_formula(df, expression)
    if isinstance(result, pd.Series):
        preview = pd.DataFrame({"Calculated result": result.head(limit)})
        return result, preview
    return result, pd.DataFrame({"Calculated result": [result]})
