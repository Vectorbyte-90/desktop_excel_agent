from __future__ import annotations

import re
from typing import Any, Optional

import pandas as pd
from openpyxl.utils.cell import get_column_letter

from ingestion import WorkbookData
from query_engine import (
    _build_filter_mask,
    _to_python_scalar,
    resolve_column_name,
    resolve_sheet_name,
)
from schemas import PivotResult, PivotSpec


PANDAS_AGGFUNC = {
    "SUM": "sum",
    "COUNT": "count",
    "AVG": "mean",
    "MIN": "min",
    "MAX": "max",
}

EXCEL_IFS_FUNC = {
    "SUM": "SUMIFS",
    "COUNT": "COUNTIFS",
    "AVG": "AVERAGEIFS",
}


def _format_sheet_prefix(sheet_name: str) -> str:
    if re.fullmatch(r"[A-Za-z0-9_]+", sheet_name):
        return f"{sheet_name}!"
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'!"


def _quote_excel_literal(value: str) -> str:
    return '"' + value.replace('"', '""') + '"'


def build_pivot_table(
    workbook_data: WorkbookData,
    spec: PivotSpec,
    *,
    source_sheet: Optional[str] = None,
    default_sheet: Optional[str] = None,
) -> PivotResult:
    """Compute a pivot summary table via pandas and optionally generate live Excel IFS formulas."""
    sheet_name = resolve_sheet_name(workbook_data, source_sheet, default_sheet)
    df = workbook_data.get_df(sheet_name).copy()
    sheet_prof = workbook_data.profile.sheets[sheet_name]

    if not spec.index:
        raise ValueError("Pivot table requires at least one row grouping column ('index').")

    index_cols = [resolve_column_name(workbook_data, sheet_name, c) for c in spec.index]
    col_dims = [resolve_column_name(workbook_data, sheet_name, c) for c in spec.columns]

    overlap = set(index_cols) & set(col_dims)
    if overlap:
        raise ValueError(f"Column(s) cannot appear in both pivot rows and columns: {', '.join(sorted(overlap))}")

    value_cols = [resolve_column_name(workbook_data, sheet_name, c) for c in spec.values]
    if not value_cols:
        if spec.aggfunc == "COUNT":
            # Count rows using any column not in index/columns, or fallback to first index col.
            non_dim = [c for c in df.columns if c not in index_cols and c not in col_dims]
            value_cols = [non_dim[0] if non_dim else index_cols[0]]
        else:
            numeric_candidates = [
                c for c in df.columns if c not in index_cols and c not in col_dims and pd.api.types.is_numeric_dtype(df[c])
            ]
            if not numeric_candidates:
                raise ValueError(f"No numeric column found in '{sheet_name}' to aggregate with {spec.aggfunc}.")
            value_cols = [numeric_candidates[0]]

    if spec.aggfunc != "COUNT":
        for v_col in value_cols:
            coerced = pd.to_numeric(df[v_col], errors="coerce")
            if df[v_col].dropna().any() and coerced.notna().sum() == 0:
                raise ValueError(f"Column '{v_col}' is not numeric and cannot be aggregated with {spec.aggfunc}.")
            df[v_col] = coerced

    applied_filters: list[str] = []
    if spec.filters:
        masks = []
        for cond in spec.filters:
            mask, desc = _build_filter_mask(df, cond, workbook_data, sheet_name)
            masks.append(mask)
            applied_filters.append(desc)
        combined = masks[0]
        for next_mask in masks[1:]:
            combined = (combined & next_mask) if spec.filter_logic == "AND" else (combined | next_mask)
        df = df.loc[combined].copy()

    # Normalize grouping keys to clean strings
    for dim in index_cols + col_dims:
        df[dim] = df[dim].fillna("(blank)").astype(str).str.strip().replace("", "(blank)")

    agg_name = PANDAS_AGGFUNC[spec.aggfunc]
    warnings: list[str] = []

    if df.empty:
        out_cols = index_cols + ([f"{spec.aggfunc.title()} ({v})" for v in value_cols] if not col_dims else [])
        return PivotResult(
            source_sheet=sheet_name,
            target_sheet_name=spec.target_sheet_name or f"Pivot_{sheet_name}",
            index_columns=index_cols,
            columns=out_cols,
            rows=[],
            row_count=0,
            formula_rows=[],
            numeric_columns=[c for c in out_cols if c not in index_cols],
            include_totals=spec.include_totals,
            applied_filters=applied_filters,
            summary_text=f"No matching records in '{sheet_name}' for pivot table.",
            warnings=warnings,
        )

    # Track exact column-dimension metadata for formula generation
    col_header_specs: list[tuple[str, str, tuple[str, ...]]] = []  # (display_name, val_col, col_dim_key_tuple)

    if col_dims:
        pivoted = pd.pivot_table(
            df,
            index=index_cols,
            columns=col_dims,
            values=value_cols,
            aggfunc=agg_name,
            fill_value=0 if spec.aggfunc in ("SUM", "COUNT") else None,
        )
        # Flatten MultiIndex columns consistently: (value_col, dim1, [dim2...])
        flat_cols: list[str] = []
        multi_val = len(value_cols) > 1
        if not multi_val and len(value_cols) == 1 and isinstance(pivoted.columns, pd.MultiIndex):
            # When values=[col], pandas puts value_col at level 0
            pass

        new_cols = []
        for col_key in pivoted.columns:
            if isinstance(col_key, tuple):
                v_col = str(col_key[0])
                dim_keys = tuple(str(k) for k in col_key[1:])
                dim_label = " / ".join(dim_keys)
                display = f"{v_col} - {dim_label}" if multi_val else dim_label
            else:
                v_col = value_cols[0]
                dim_keys = (str(col_key),)
                display = str(col_key)
            new_cols.append(display)
            flat_cols.append(display)
            col_header_specs.append((display, v_col, dim_keys))

        pivoted.columns = flat_cols
        result_df = pivoted.reset_index()

        # Add horizontal row Total for single-value SUM/COUNT 2D pivots
        if spec.include_totals and not multi_val and spec.aggfunc in ("SUM", "COUNT"):
            result_df["Total"] = result_df[flat_cols].sum(axis=1)
    else:
        grouped = df.groupby(index_cols, dropna=False, sort=True)
        records: list[dict[str, Any]] = []
        agg_display_names: list[str] = []
        for v_col in value_cols:
            if spec.aggfunc == "COUNT" and len(value_cols) == 1:
                disp = "Count"
            else:
                disp = f"{spec.aggfunc.title()} ({v_col})"
            agg_display_names.append(disp)
            col_header_specs.append((disp, v_col, ()))

        for keys, group_slice in grouped:
            key_tuple = keys if isinstance(keys, tuple) else (keys,)
            row_dict: dict[str, Any] = {idx_c: k for idx_c, k in zip(index_cols, key_tuple)}
            for disp, v_col, _ in col_header_specs:
                if spec.aggfunc == "COUNT":
                    row_dict[disp] = int(len(group_slice)) if v_col in index_cols else int(group_slice[v_col].notna().sum())
                elif spec.aggfunc == "SUM":
                    row_dict[disp] = _to_python_scalar(group_slice[v_col].dropna().sum())
                elif spec.aggfunc == "AVG":
                    s = group_slice[v_col].dropna()
                    row_dict[disp] = round(float(s.mean()), 4) if not s.empty else None
                elif spec.aggfunc == "MIN":
                    s = group_slice[v_col].dropna()
                    row_dict[disp] = _to_python_scalar(s.min()) if not s.empty else None
                elif spec.aggfunc == "MAX":
                    s = group_slice[v_col].dropna()
                    row_dict[disp] = _to_python_scalar(s.max()) if not s.empty else None
            records.append(row_dict)
        result_df = pd.DataFrame(records)

    columns = list(result_df.columns)
    clean_rows = [
        {k: _to_python_scalar(v) for k, v in row.items()}
        for row in result_df.to_dict(orient="records")
    ]
    numeric_cols = [c for c in columns if c not in index_cols]

    # Build live Excel formulas when supported
    formula_rows: list[dict[str, str]] = []
    has_blank_keys = any(row.get(c) == "(blank)" for row in clean_rows for c in index_cols)
    can_use_formulas = (
        spec.use_excel_formulas
        and not applied_filters
        and spec.aggfunc in EXCEL_IFS_FUNC
        and sheet_prof.first_data_row is not None
        and sheet_prof.last_data_row is not None
        and not has_blank_keys
    )

    if spec.use_excel_formulas and not can_use_formulas:
        if applied_filters:
            warnings.append("Pivot uses computed values because filters were applied.")
        elif spec.aggfunc not in EXCEL_IFS_FUNC:
            warnings.append(f"Pivot uses computed values because {spec.aggfunc} has no universal *IFS Excel function.")
        elif has_blank_keys:
            warnings.append("Pivot uses computed values because some grouping keys are blank.")

    if can_use_formulas:
        src_prefix = _format_sheet_prefix(sheet_name)
        src_letters = workbook_data.column_letters[sheet_name]
        f_row = sheet_prof.first_data_row
        l_row = sheet_prof.last_data_row
        ifs_func = EXCEL_IFS_FUNC[spec.aggfunc]

        for r_offset, row_data in enumerate(clean_rows, start=2):
            f_map: dict[str, str] = {}
            idx_criteria_pairs: list[str] = []
            for idx_pos, idx_col in enumerate(index_cols):
                src_letter = src_letters[idx_col]
                piv_col_letter = get_column_letter(idx_pos + 1)
                idx_criteria_pairs.append(f"{src_prefix}${src_letter}${f_row}:${src_letter}${l_row}")
                idx_criteria_pairs.append(f"{piv_col_letter}{r_offset}")

            first_val_col_letter: Optional[str] = None
            last_val_col_letter: Optional[str] = None

            for disp, v_col, dim_keys in col_header_specs:
                col_pos = columns.index(disp) + 1
                piv_col_letter = get_column_letter(col_pos)
                if first_val_col_letter is None:
                    first_val_col_letter = piv_col_letter
                last_val_col_letter = piv_col_letter

                criteria_parts = list(idx_criteria_pairs)
                for dim_idx, dim_col in enumerate(col_dims):
                    dim_src_letter = src_letters[dim_col]
                    criteria_parts.append(f"{src_prefix}${dim_src_letter}${f_row}:${dim_src_letter}${l_row}")
                    if len(col_dims) == 1 and len(value_cols) == 1:
                        criteria_parts.append(f"{piv_col_letter}$1")
                    else:
                        criteria_parts.append(_quote_excel_literal(dim_keys[dim_idx]))

                if ifs_func == "COUNTIFS":
                    f_map[disp] = f"=COUNTIFS({', '.join(criteria_parts)})"
                else:
                    val_src_letter = src_letters[v_col]
                    sum_range = f"{src_prefix}${val_src_letter}${f_row}:${val_src_letter}${l_row}"
                    f_map[disp] = f"={ifs_func}({sum_range}, {', '.join(criteria_parts)})"

            if "Total" in columns and first_val_col_letter and last_val_col_letter:
                f_map["Total"] = f"=SUM({first_val_col_letter}{r_offset}:{last_val_col_letter}{r_offset})"

            formula_rows.append(f_map)

    target_sheet = spec.target_sheet_name or f"Pivot_{sheet_name}"
    dim_desc = " x ".join([", ".join(index_cols)] + ([", ".join(col_dims)] if col_dims else []))
    summary_text = f"Pivot ({spec.aggfunc} of {', '.join(value_cols)} by {dim_desc}) -> {len(clean_rows)} row(s)."

    return PivotResult(
        source_sheet=sheet_name,
        target_sheet_name=target_sheet,
        index_columns=index_cols,
        columns=columns,
        rows=clean_rows,
        row_count=len(clean_rows),
        formula_rows=formula_rows,
        numeric_columns=numeric_cols,
        include_totals=spec.include_totals,
        applied_filters=applied_filters,
        summary_text=summary_text,
        warnings=warnings,
    )
