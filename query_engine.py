from __future__ import annotations

import re
from datetime import date, datetime
from typing import Any, Optional

import numpy as np
import pandas as pd

from ingestion import WorkbookData
from schemas import AggregationSpec, AgentPlan, FilterCondition, QueryResult


NUMERIC_STR_RE = re.compile(r"^(?:[A-Za-z]{1,5}\s*|[$€£¥₹]\s*)?([+-]?\d[\d,]*(?:\.\d+)?)$")

AGG_LABELS = {
    "COUNT": "Count",
    "SUM": "Total",
    "AVG": "Average",
    "MIN": "Min",
    "MAX": "Max",
    "MEDIAN": "Median",
    "DISTINCT_COUNT": "Distinct",
}


def resolve_sheet_name(workbook_data: WorkbookData, requested: Optional[str], default_sheet: Optional[str] = None) -> str:
    """Resolve a sheet name case-insensitively, falling back to default or first non-empty sheet."""
    candidate = requested or default_sheet
    if candidate:
        for name in workbook_data.profile.sheet_names:
            if name.casefold() == candidate.strip().casefold():
                if workbook_data.profile.sheets[name].is_empty:
                    raise ValueError(f"Worksheet '{name}' is empty.")
                return name
        raise ValueError(
            f"Worksheet '{candidate}' was not found. Available: {', '.join(workbook_data.profile.sheet_names)}"
        )

    for name in workbook_data.profile.sheet_names:
        if not workbook_data.profile.sheets[name].is_empty:
            return name
    raise ValueError("The workbook contains no non-empty worksheets.")


def resolve_column_name(workbook_data: WorkbookData, sheet_name: str, column_ref: str) -> str:
    """Resolve a column header or Excel column letter (e.g. 'B' or 'column B') to DataFrame column name."""
    df = workbook_data.get_df(sheet_name)
    ref = column_ref.strip().strip('"')
    if not ref:
        raise ValueError("Column reference cannot be empty.")

    # 1. Exact or case-insensitive header match
    for col in df.columns:
        if col == ref:
            return col
    for col in df.columns:
        if col.casefold() == ref.casefold():
            return col

    # 2. Match "column X" or bare Excel column letter
    letter_candidate = ref[7:].strip().upper() if ref.casefold().startswith("column ") else ref.upper()
    letter_map = workbook_data.column_letters.get(sheet_name, {})
    for col_name, letter in letter_map.items():
        if letter == letter_candidate:
            return col_name

    available = ", ".join(f"{letter_map.get(c, '?')}: {c}" for c in df.columns)
    raise ValueError(f"Column '{column_ref}' not found in '{sheet_name}'. Available columns: {available}")


def _parse_number(raw: Any) -> float:
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return float(raw)
    if isinstance(raw, str):
        match = NUMERIC_STR_RE.match(raw.strip())
        if match:
            return float(match.group(1).replace(",", ""))
    raise ValueError(f"Expected a numeric filter value, got '{raw}'.")


def _to_python_scalar(val: Any) -> Any:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return None
    if pd.isna(val):
        return None
    if isinstance(val, (np.integer,)):
        return int(val)
    if isinstance(val, (np.floating,)):
        f = float(val)
        return int(f) if f.is_integer() else round(f, 6)
    if isinstance(val, (pd.Timestamp, datetime)):
        return val.strftime("%Y-%m-%d %H:%M:%S") if (val.hour or val.minute or val.second) else val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.isoformat()
    if isinstance(val, float) and val.is_integer():
        return int(val)
    return val


def _build_filter_mask(
    df: pd.DataFrame,
    cond: FilterCondition,
    workbook_data: WorkbookData,
    sheet_name: str,
) -> tuple[pd.Series, str]:
    col_name = resolve_column_name(workbook_data, sheet_name, cond.column)
    series = df[col_name]
    op = cond.operator

    if op == "is_null":
        return series.isna(), f"{col_name} is empty"
    if op == "not_null":
        return series.notna(), f"{col_name} is not empty"

    if op in ("contains", "not_contains"):
        if cond.value is None:
            raise ValueError(f"Filter '{op}' on '{col_name}' requires a value.")
        needle = str(cond.value)
        mask = series.astype("string").str.contains(needle, case=False, na=False, regex=False)
        if op == "not_contains":
            return ~mask, f"{col_name} does not contain '{needle}'"
        return mask, f"{col_name} contains '{needle}'"

    if op == "in":
        raw_vals = cond.values if cond.values is not None else ([str(cond.value)] if cond.value is not None else [])
        if not raw_vals:
            raise ValueError(f"Filter 'in' on '{col_name}' requires a list of values.")
        if pd.api.types.is_numeric_dtype(series):
            targets = [_parse_number(v) for v in raw_vals]
            return series.isin(targets), f"{col_name} in {targets}"
        targets_lower = {str(v).strip().casefold() for v in raw_vals}
        mask = series.astype("string").str.strip().str.casefold().isin(targets_lower).fillna(False)
        return mask, f"{col_name} in {raw_vals}"

    if op == "between":
        if cond.value is None or cond.value_end is None:
            raise ValueError(f"Filter 'between' on '{col_name}' requires value and value_end.")
        if pd.api.types.is_numeric_dtype(series):
            lo, hi = _parse_number(cond.value), _parse_number(cond.value_end)
            if lo > hi:
                lo, hi = hi, lo
            return series.between(lo, hi, inclusive="both").fillna(False), f"{col_name} between {lo} and {hi}"
        if pd.api.types.is_datetime64_any_dtype(series):
            lo_dt = pd.to_datetime(cond.value)
            hi_dt = pd.to_datetime(cond.value_end)
            if lo_dt > hi_dt:
                lo_dt, hi_dt = hi_dt, lo_dt
            return series.between(lo_dt, hi_dt, inclusive="both").fillna(False), f"{col_name} between {cond.value} and {cond.value_end}"
        raise ValueError(f"'between' filter requires a numeric or date column ('{col_name}').")

    if cond.value is None:
        raise ValueError(f"Filter '{op}' on '{col_name}' requires a value.")

    if pd.api.types.is_numeric_dtype(series):
        target = _parse_number(cond.value)
        cmp_map = {
            "=": series == target,
            "!=": series != target,
            ">": series > target,
            ">=": series >= target,
            "<": series < target,
            "<=": series <= target,
        }
        return cmp_map[op].fillna(False), f"{col_name} {op} {target:g}"

    if pd.api.types.is_datetime64_any_dtype(series):
        target_dt = pd.to_datetime(cond.value)
        cmp_map = {
            "=": series == target_dt,
            "!=": series != target_dt,
            ">": series > target_dt,
            ">=": series >= target_dt,
            "<": series < target_dt,
            "<=": series <= target_dt,
        }
        return cmp_map[op].fillna(False), f"{col_name} {op} {cond.value}"

    target_str = str(cond.value).strip()
    norm_series = series.astype("string").str.strip()
    if op == "=":
        return (norm_series.str.casefold() == target_str.casefold()).fillna(False), f"{col_name} = '{target_str}'"
    if op == "!=":
        return (norm_series.str.casefold() != target_str.casefold()).fillna(True), f"{col_name} != '{target_str}'"

    cmp_str_map = {
        ">": norm_series > target_str,
        ">=": norm_series >= target_str,
        "<": norm_series < target_str,
        "<=": norm_series <= target_str,
    }
    return cmp_str_map[op].fillna(False), f"{col_name} {op} '{target_str}'"


def _compute_agg_value(df_slice: pd.DataFrame, spec: AggregationSpec, resolved_col: Optional[str]) -> Any:
    if spec.op == "COUNT":
        if resolved_col is None:
            return int(len(df_slice))
        return int(df_slice[resolved_col].notna().sum())

    if resolved_col is None:
        raise ValueError(f"Aggregation '{spec.op}' requires a column.")

    series = df_slice[resolved_col]
    if spec.op == "DISTINCT_COUNT":
        return int(series.dropna().nunique())

    numeric = pd.to_numeric(series, errors="coerce")
    non_null_orig = series.dropna()
    if not non_null_orig.empty and numeric.notna().sum() == 0:
        raise ValueError(f"Column '{resolved_col}' is not numeric and cannot be aggregated with {spec.op}.")

    clean = numeric.dropna()
    if clean.empty:
        return 0 if spec.op == "SUM" else None

    if spec.op == "SUM":
        return _to_python_scalar(clean.sum())
    if spec.op == "AVG":
        return round(float(clean.mean()), 4)
    if spec.op == "MIN":
        return _to_python_scalar(clean.min())
    if spec.op == "MAX":
        return _to_python_scalar(clean.max())
    if spec.op == "MEDIAN":
        return round(float(clean.median()), 4)
    raise ValueError(f"Unsupported aggregation op: {spec.op}")


def _default_agg_alias(spec: AggregationSpec, resolved_col: Optional[str]) -> str:
    if spec.alias:
        return spec.alias.strip()
    label = AGG_LABELS.get(spec.op, spec.op.title())
    return f"{label} ({resolved_col})" if resolved_col else label


def execute_query(
    workbook_data: WorkbookData,
    plan: AgentPlan,
    default_sheet: Optional[str] = None,
) -> QueryResult:
    """Execute a structured QUERY plan deterministically via pandas."""
    sheet_name = resolve_sheet_name(workbook_data, plan.sheet_name, default_sheet)
    df = workbook_data.get_df(sheet_name).copy()

    filter_descriptions: list[str] = []
    if plan.filters:
        masks: list[pd.Series] = []
        for cond in plan.filters:
            mask, desc = _build_filter_mask(df, cond, workbook_data, sheet_name)
            masks.append(mask)
            filter_descriptions.append(desc)

        combined = masks[0]
        for next_mask in masks[1:]:
            combined = (combined & next_mask) if plan.filter_logic == "AND" else (combined | next_mask)
        df = df.loc[combined].copy()

    group_cols = [resolve_column_name(workbook_data, sheet_name, g) for g in plan.group_by]
    aggs = list(plan.aggregations)

    # Mirror intuitive behavior: grouping without explicit aggregation yields Count + Total of first numeric col.
    if group_cols and not aggs:
        aggs.append(AggregationSpec(op="COUNT", alias="Count"))
        for col in df.columns:
            if col not in group_cols and pd.api.types.is_numeric_dtype(df[col]):
                aggs.append(AggregationSpec(op="SUM", column=col, alias=f"Total {col}"))
                break

    if aggs or group_cols:
        resolved_aggs: list[tuple[AggregationSpec, Optional[str], str]] = []
        for spec in aggs:
            r_col = resolve_column_name(workbook_data, sheet_name, spec.column) if spec.column else None
            alias = _default_agg_alias(spec, r_col)
            resolved_aggs.append((spec, r_col, alias))

        if group_cols:
            grouped_df = df.copy()
            for g_col in group_cols:
                grouped_df[g_col] = grouped_df[g_col].fillna("(blank)").astype(str).str.strip().replace("", "(blank)")

            records: list[dict[str, Any]] = []
            for keys, group_slice in grouped_df.groupby(group_cols, dropna=False, sort=False):
                key_tuple = keys if isinstance(keys, tuple) else (keys,)
                row_dict: dict[str, Any] = {
                    g_col: key_val for g_col, key_val in zip(group_cols, key_tuple)
                }
                for spec, r_col, alias in resolved_aggs:
                    row_dict[alias] = _compute_agg_value(group_slice, spec, r_col)
                records.append(row_dict)
            result_df = pd.DataFrame(records)
            if result_df.empty:
                result_df = pd.DataFrame(columns=group_cols + [alias for _, _, alias in resolved_aggs])
        else:
            row_dict = {
                alias: _compute_agg_value(df, spec, r_col)
                for spec, r_col, alias in resolved_aggs
            }
            result_df = pd.DataFrame([row_dict])
    else:
        if plan.select_columns:
            selected = [resolve_column_name(workbook_data, sheet_name, c) for c in plan.select_columns]
            result_df = df[selected].copy()
        else:
            result_df = df.copy()

    # Apply sorting
    if plan.sort_by and not result_df.empty:
        sort_cols: list[str] = []
        ascending: list[bool] = []
        result_col_lookup = {c.casefold(): c for c in result_df.columns}
        for sort_spec in plan.sort_by:
            target = result_col_lookup.get(sort_spec.column.strip().casefold())
            if target is None:
                try:
                    resolved = resolve_column_name(workbook_data, sheet_name, sort_spec.column)
                    if resolved in result_df.columns:
                        target = resolved
                except ValueError:
                    target = None
            if target is not None:
                sort_cols.append(target)
                ascending.append(not sort_spec.descending)
        if sort_cols:
            result_df = result_df.sort_values(by=sort_cols, ascending=ascending, kind="mergesort")

    if plan.limit is not None and plan.limit > 0:
        result_df = result_df.head(plan.limit)

    clean_rows = [
        {k: _to_python_scalar(v) for k, v in row.items()}
        for row in result_df.to_dict(orient="records")
    ]
    columns = list(result_df.columns)

    totals: dict[str, float] = {}
    if len(clean_rows) > 1:
        for col in columns:
            if col in group_cols:
                continue
            vals = [r[col] for r in clean_rows if isinstance(r.get(col), (int, float)) and not isinstance(r.get(col), bool)]
            if vals and len(vals) == sum(1 for r in clean_rows if r.get(col) is not None):
                totals[col] = round(float(sum(vals)), 6)

    if not clean_rows:
        summary_text = f"No matching records in '{sheet_name}'."
    elif len(clean_rows) == 1 and (aggs and not group_cols):
        parts = [f"{k}: {v:,}" if isinstance(v, (int, float)) else f"{k}: {v}" for k, v in clean_rows[0].items()]
        summary_text = " | ".join(parts)
    else:
        summary_text = f"Returned {len(clean_rows)} row(s) from '{sheet_name}'."

    return QueryResult(
        sheet_name=sheet_name,
        columns=columns,
        rows=clean_rows,
        row_count=len(clean_rows),
        summary_text=summary_text,
        applied_filters=filter_descriptions,
        totals=totals or None,
    )
