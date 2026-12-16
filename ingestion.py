from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter

from schemas import ColumnProfile, SheetProfile, WorkbookProfile


CURRENCY_CLEAN_RE = re.compile(r"^(?:[A-Za-z]{1,5}\s*|[$€£¥₹]\s*)?([+-]?\d[\d,]*(?:\.\d+)?)$")


@dataclass
class WorkbookData:
    """In-memory representation of an ingested workbook for CLI or GUI use."""

    profile: WorkbookProfile
    dataframes: dict[str, pd.DataFrame] = field(default_factory=dict)
    row_maps: dict[str, list[int]] = field(default_factory=dict)
    column_letters: dict[str, dict[str, str]] = field(default_factory=dict)

    def get_df(self, sheet_name: str) -> pd.DataFrame:
        if sheet_name not in self.dataframes:
            raise KeyError(f"Sheet '{sheet_name}' has no loaded tabular data.")
        return self.dataframes[sheet_name]


def _is_blank_cell(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str) and not value.strip():
        return True
    return False


def _detect_header_row(rows: list[tuple[int, tuple[Any, ...]]], max_used_col: int) -> int | None:
    """Score leading non-empty rows to locate the true table header row."""
    if not rows:
        return None

    best_row: Optional[int] = None
    best_score = float("-inf")

    for pos, (row_idx, values) in enumerate(rows[:25]):
        non_empty = [v for v in values[:max_used_col] if not _is_blank_cell(v)]
        total = len(non_empty)
        if total == 0:
            continue

        str_vals = [v.strip() for v in non_empty if isinstance(v, str) and v.strip()]
        num_or_date = sum(
            1 for v in non_empty if isinstance(v, (int, float, datetime, date)) and not isinstance(v, bool)
        )
        coverage = total / max(max_used_col, 1)
        all_strings = len(str_vals) == total
        distinct_ratio = len({s.casefold() for s in str_vals}) / max(len(str_vals), 1)
        sentence_like = sum(1 for s in str_vals if len(s) > 45 or s.endswith("."))
        has_following_rows = pos + 1 < len(rows)

        score = coverage * 5.0
        score += 3.0 if all_strings else -2.5 * num_or_date
        score += 1.5 if total >= 2 else -1.0
        if distinct_ratio == 1.0 and total >= 2:
            score += 1.0
        score -= 1.5 * sentence_like
        if has_following_rows:
            score += 0.5
        score += 0.01 * (25 - pos)

        if score > best_score:
            best_score = score
            best_row = row_idx

    return best_row


def _clean_headers(raw_headers: tuple[Any, ...], max_cols: int) -> tuple[list[str], list[Optional[str]]]:
    """Build unique, non-empty column names while tracking original header labels."""
    seen: dict[str, int] = {}
    cleaned: list[str] = []
    originals: list[Optional[str]] = []

    for idx in range(1, max_cols + 1):
        raw = raw_headers[idx - 1] if idx - 1 < len(raw_headers) else None
        orig = str(raw).strip() if not _is_blank_cell(raw) else None
        base = orig or f"Column_{get_column_letter(idx)}"

        count = seen.get(base, 0) + 1
        seen[base] = count
        name = base if count == 1 else f"{base}_{count}"
        cleaned.append(name)
        originals.append(orig)

    return cleaned, originals


def _try_parse_numeric_series(series: pd.Series) -> tuple[pd.Series, bool]:
    """Coerce numeric or currency-formatted strings into numeric dtype when valid."""
    if pd.api.types.is_numeric_dtype(series):
        return series, True

    non_null = series.dropna()
    if non_null.empty:
        return series, False

    parsed_values: list[float] = []
    for val in non_null:
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            parsed_values.append(float(val))
            continue
        if isinstance(val, str):
            match = CURRENCY_CLEAN_RE.match(val.strip())
            if match:
                parsed_values.append(float(match.group(1).replace(",", "")))
                continue
        return series, False

    def _convert(v: Any) -> Any:
        if pd.isna(v):
            return None
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return v
        if isinstance(v, str):
            match = CURRENCY_CLEAN_RE.match(v.strip())
            if match:
                num = float(match.group(1).replace(",", ""))
                return int(num) if num.is_integer() else num
        return None

    converted = series.map(_convert)
    return pd.to_numeric(converted, errors="coerce"), True


def _infer_dtype_label(series: pd.Series) -> str:
    non_null = series.dropna()
    if non_null.empty:
        return "empty"
    if pd.api.types.is_bool_dtype(series):
        return "boolean"
    if pd.api.types.is_integer_dtype(series):
        return "integer"
    if pd.api.types.is_float_dtype(series):
        return "number"
    if pd.api.types.is_datetime64_any_dtype(series):
        return "date"
    if all(isinstance(v, (datetime, date)) for v in non_null):
        return "date"
    if all(isinstance(v, bool) for v in non_null):
        return "boolean"
    if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in non_null):
        return "number"
    types = {type(v).__name__ for v in non_null}
    if len(types) > 1:
        return "mixed"
    return "text"


def _format_sample(val: Any) -> str:
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.isoformat()
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val)


def load_workbook_data(
    file_path: str | Path,
    header_row_overrides: Optional[dict[str, int]] = None,
) -> WorkbookData:
    """Ingest an .xlsx workbook using openpyxl + pandas and build a WorkbookData profile."""
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {file_path}")

    header_row_overrides = header_row_overrides or {}

    wb_values = load_workbook(path, read_only=True, data_only=True)
    wb_formulas = load_workbook(path, read_only=True, data_only=False)

    sheet_profiles: dict[str, SheetProfile] = {}
    dataframes: dict[str, pd.DataFrame] = {}
    row_maps: dict[str, list[int]] = {}
    column_letters_map: dict[str, dict[str, str]] = {}

    try:
        sheet_names = list(wb_values.sheetnames)
        for sheet_name in sheet_names:
            ws_val = wb_values[sheet_name]
            ws_frm = wb_formulas[sheet_name]

            all_rows: list[tuple[int, tuple[Any, ...]]] = []
            max_used_col = 0
            for r_idx, row_vals in enumerate(ws_val.iter_rows(values_only=True), start=1):
                if any(not _is_blank_cell(v) for v in row_vals):
                    last_non_empty = max(
                        c_idx for c_idx, v in enumerate(row_vals, start=1) if not _is_blank_cell(v)
                    )
                    max_used_col = max(max_used_col, last_non_empty)
                    all_rows.append((r_idx, row_vals))

            if not all_rows or max_used_col == 0:
                sheet_profiles[sheet_name] = SheetProfile(name=sheet_name, is_empty=True)
                dataframes[sheet_name] = pd.DataFrame()
                row_maps[sheet_name] = []
                column_letters_map[sheet_name] = {}
                continue

            override_row = header_row_overrides.get(sheet_name)
            if override_row is not None:
                if override_row < 1:
                    raise ValueError(f"Header row override for '{sheet_name}' must be >= 1.")
                header_row = override_row
            else:
                header_row = _detect_header_row(all_rows, max_used_col) or 1

            notes: list[str] = []
            for r_idx, row_vals in all_rows:
                if r_idx >= header_row:
                    break
                cell_parts = [
                    f"{get_column_letter(c_idx)}{r_idx}={_format_sample(v)}"
                    for c_idx, v in enumerate(row_vals[:max_used_col], start=1)
                    if not _is_blank_cell(v)
                ]
                if cell_parts:
                    notes.append(f"Row {r_idx}: " + ", ".join(cell_parts))

            raw_header_tuple: tuple[Any, ...] = ()
            for r_idx, row_vals in all_rows:
                if r_idx == header_row:
                    raw_header_tuple = row_vals
                    break

            col_names, orig_names = _clean_headers(raw_header_tuple, max_used_col)

            data_records: list[list[Any]] = []
            excel_rows: list[int] = []
            for r_idx, row_vals in all_rows:
                if r_idx <= header_row:
                    continue
                padded = list(row_vals[:max_used_col])
                if len(padded) < max_used_col:
                    padded.extend([None] * (max_used_col - len(padded)))
                if all(_is_blank_cell(v) for v in padded):
                    continue
                normalized = [v.strip() if isinstance(v, str) else v for v in padded]
                data_records.append(normalized)
                excel_rows.append(r_idx)

            df = pd.DataFrame(data_records, columns=col_names)
            warnings: list[str] = []

            # Inspect formula presence and number formats per column from wb_formulas.
            formula_cols = [False] * max_used_col
            col_formats: list[Optional[str]] = [None] * max_used_col
            excel_row_set = set(excel_rows)
            for r_idx, cell_row in enumerate(
                ws_frm.iter_rows(min_row=header_row + 1, max_col=max_used_col),
                start=header_row + 1,
            ):
                if r_idx not in excel_row_set:
                    continue
                for c_idx, cell in enumerate(cell_row):
                    val = cell.value
                    if isinstance(val, str) and val.startswith("="):
                        formula_cols[c_idx] = True
                    if col_formats[c_idx] is None and cell.number_format and cell.number_format != "General":
                        col_formats[c_idx] = cell.number_format

            col_profiles: list[ColumnProfile] = []
            sheet_col_letters: dict[str, str] = {}
            for idx, col_name in enumerate(col_names):
                letter = get_column_letter(idx + 1)
                sheet_col_letters[col_name] = letter

                coerced_series, converted = _try_parse_numeric_series(df[col_name])
                if converted:
                    df[col_name] = coerced_series
                elif df[col_name].dtype == object:
                    # Try parsing uniform date strings cleanly if applicable
                    non_null = df[col_name].dropna()
                    if not non_null.empty and all(isinstance(v, (datetime, date)) for v in non_null):
                        df[col_name] = pd.to_datetime(df[col_name], errors="coerce")

                dtype_label = _infer_dtype_label(df[col_name])
                if dtype_label == "mixed":
                    warnings.append(f"Column '{col_name}' ({letter}) contains mixed data types.")
                if formula_cols[idx] and df[col_name].isna().all() and excel_rows:
                    warnings.append(
                        f"Column '{col_name}' ({letter}) has formulas without cached values; open & save in Excel to populate cached values."
                    )

                non_null_vals = df[col_name].dropna()
                samples = [_format_sample(v) for v in non_null_vals.head(3).tolist()]
                col_profiles.append(
                    ColumnProfile(
                        letter=letter,
                        index=idx + 1,
                        name=col_name,
                        original_name=orig_names[idx],
                        dtype=dtype_label,
                        non_null_count=int(df[col_name].notna().sum()),
                        null_count=int(df[col_name].isna().sum()),
                        has_formulas=formula_cols[idx],
                        number_format=col_formats[idx],
                        sample_values=samples,
                    )
                )

            sample_rows = [
                {k: (None if pd.isna(v) else _format_sample(v) if isinstance(v, (datetime, date)) else v) for k, v in row.items()}
                for row in df.head(5).to_dict(orient="records")
            ]

            sheet_profiles[sheet_name] = SheetProfile(
                name=sheet_name,
                is_empty=False,
                header_row=header_row,
                first_data_row=excel_rows[0] if excel_rows else header_row + 1,
                last_data_row=excel_rows[-1] if excel_rows else header_row,
                row_count=len(df),
                column_count=max_used_col,
                columns=col_profiles,
                sample_rows=sample_rows,
                notes=notes,
                warnings=warnings,
            )
            dataframes[sheet_name] = df
            row_maps[sheet_name] = excel_rows
            column_letters_map[sheet_name] = sheet_col_letters
    finally:
        wb_values.close()
        wb_formulas.close()

    profile = WorkbookProfile(
        file_path=str(path),
        sheet_names=sheet_names,
        sheets=sheet_profiles,
    )
    return WorkbookData(
        profile=profile,
        dataframes=dataframes,
        row_maps=row_maps,
        column_letters=column_letters_map,
    )
