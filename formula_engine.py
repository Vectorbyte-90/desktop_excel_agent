from __future__ import annotations

import re
from typing import Optional

from openpyxl.utils.cell import column_index_from_string, get_column_letter

from ingestion import WorkbookData
from query_engine import resolve_sheet_name
from schemas import (
    AgentPlan,
    FormulaPlanResult,
    ResolvedFormulaColumn,
    ResolvedSummaryFormula,
)


ALLOWED_EXCEL_FUNCTIONS = {
    "ABS",
    "AND",
    "AVERAGE",
    "AVERAGEIF",
    "AVERAGEIFS",
    "CEILING",
    "CONCAT",
    "CONCATENATE",
    "COUNT",
    "COUNTA",
    "COUNTBLANK",
    "COUNTIF",
    "COUNTIFS",
    "DATE",
    "DATEDIF",
    "DAY",
    "FLOOR",
    "HLOOKUP",
    "IF",
    "IFERROR",
    "IFS",
    "INDEX",
    "ISBLANK",
    "ISNUMBER",
    "LARGE",
    "LEFT",
    "LEN",
    "LOWER",
    "MATCH",
    "MAX",
    "MEDIAN",
    "MID",
    "MIN",
    "MOD",
    "MONTH",
    "NOT",
    "OR",
    "PERCENTILE",
    "POWER",
    "PROPER",
    "RANK",
    "RIGHT",
    "ROUND",
    "ROUNDDOWN",
    "ROUNDUP",
    "SMALL",
    "SQRT",
    "STDEV",
    "SUM",
    "SUMIF",
    "SUMIFS",
    "SUMPRODUCT",
    "TEXT",
    "TODAY",
    "TRIM",
    "UPPER",
    "VALUE",
    "VAR",
    "VLOOKUP",
    "XLOOKUP",
    "YEAR",
}

PLACEHOLDER_RE = re.compile(r"\{([^{}]+)\}")
FUNC_CALL_RE = re.compile(r"([A-Za-z_][A-Za-z0-9_.]*)\s*\(")
SHEET_REF_RE = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Za-z]{1,3})\$?(\d+)")
CELL_REF_RE = re.compile(r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3})\$?(\d+)(?![A-Za-z0-9_])")


def _strip_string_literals(expr: str) -> str:
    """Remove Excel double-quoted string literals so syntax checks ignore text constants."""
    result: list[str] = []
    in_quotes = False
    i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_quotes and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_quotes = not in_quotes
            result.append(" ")
        elif not in_quotes:
            result.append(ch)
        i += 1
    if in_quotes:
        raise ValueError(f"Unclosed double quote in Excel formula: {expr}")
    return "".join(result)


def _format_sheet_prefix(sheet_name: str) -> str:
    if re.fullmatch(r"[A-Za-z0-9_]+", sheet_name):
        return f"{sheet_name}!"
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'!"


def _resolve_col_letter(
    col_ref: str,
    col_letters: dict[str, str],
) -> str:
    ref = col_ref.strip()
    for name, letter in col_letters.items():
        if name == ref or name.casefold() == ref.casefold():
            return letter
    upper = ref.upper()
    if upper in col_letters.values():
        return upper
    raise ValueError(f"Unknown column '{col_ref}' in formula template.")


XLFN_FUNCTIONS = {"XLOOKUP", "IFS", "CONCAT"}


def _split_top_level_args(arg_str: str) -> list[str]:
    """Split comma-separated Excel function arguments respecting nested parens and quotes."""
    args: list[str] = []
    buf: list[str] = []
    depth = 0
    in_quotes = False
    i = 0
    while i < len(arg_str):
        ch = arg_str[i]
        if ch == '"':
            buf.append(ch)
            if in_quotes and i + 1 < len(arg_str) and arg_str[i + 1] == '"':
                buf.append('"')
                i += 2
                continue
            in_quotes = not in_quotes
        elif not in_quotes:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 0:
                args.append("".join(buf).strip())
                buf.clear()
                i += 1
                continue
            buf.append(ch)
        else:
            buf.append(ch)
        i += 1
    tail = "".join(buf).strip()
    if tail or args:
        args.append(tail)
    return args


def _rewrite_xlookup_and_xlfn(expr: str) -> str:
    """Convert 3/4-arg XLOOKUP to universal INDEX/MATCH and prefix _xlfn. where OOXML requires it."""
    out: list[str] = []
    in_quotes = False
    i = 0
    n = len(expr)

    while i < n:
        ch = expr[i]
        if ch == '"':
            out.append(ch)
            if in_quotes and i + 1 < n and expr[i + 1] == '"':
                out.append('"')
                i += 2
                continue
            in_quotes = not in_quotes
            i += 1
            continue

        if not in_quotes and (ch.isalpha() or ch == "_"):
            start = i
            while i < n and (expr[i].isalnum() or expr[i] in "_."):
                i += 1
            ident = expr[start:i]
            j = i
            while j < n and expr[j].isspace():
                j += 1

            if j < n and expr[j] == "(":
                upper_ident = ident.upper()
                # Find matching closing parenthesis
                depth = 1
                k = j + 1
                inner_quotes = False
                while k < n and depth > 0:
                    c = expr[k]
                    if c == '"':
                        if inner_quotes and k + 1 < n and expr[k + 1] == '"':
                            k += 2
                            continue
                        inner_quotes = not inner_quotes
                    elif not inner_quotes:
                        if c == "(":
                            depth += 1
                        elif c == ")":
                            depth -= 1
                    k += 1

                if depth == 0:
                    raw_inner = expr[j + 1 : k - 1]
                    rewritten_inner = _rewrite_xlookup_and_xlfn(raw_inner)
                    if upper_ident == "XLOOKUP":
                        args = _split_top_level_args(rewritten_inner)
                        if len(args) == 3:
                            out.append(f"INDEX({args[2]}, MATCH({args[0]}, {args[1]}, 0))")
                            i = k
                            continue
                        if len(args) == 4:
                            not_found = args[3] if args[3] else '""'
                            out.append(f"IFERROR(INDEX({args[2]}, MATCH({args[0]}, {args[1]}, 0)), {not_found})")
                            i = k
                            continue
                        out.append(f"_xlfn.XLOOKUP({rewritten_inner})")
                        i = k
                        continue
                    if upper_ident in XLFN_FUNCTIONS and not upper_ident.startswith("_XLFN."):
                        out.append(f"_xlfn.{upper_ident}({rewritten_inner})")
                        i = k
                        continue
                    out.append(f"{ident}({rewritten_inner})")
                    i = k
                    continue

            out.append(ident)
            continue

        out.append(ch)
        i += 1

    return "".join(out)


def _clean_formula_whitespace(expr: str) -> str:
    """Trim leading '@' after '=' and collapse redundant whitespace outside string literals."""
    body = expr[1:].lstrip()
    if body.startswith("@"):
        body = body[1:].lstrip()

    out: list[str] = []
    in_quotes = False
    prev_space = False
    i = 0
    while i < len(body):
        ch = body[i]
        if ch == '"':
            out.append(ch)
            prev_space = False
            if in_quotes and i + 1 < len(body) and body[i + 1] == '"':
                out.append('"')
                i += 2
                continue
            in_quotes = not in_quotes
        elif in_quotes:
            out.append(ch)
        elif ch.isspace():
            if not prev_space and out and out[-1] not in "(":
                out.append(" ")
                prev_space = True
        else:
            if ch in (",", ")") and out and out[-1] == " ":
                out.pop()
            out.append(ch)
            prev_space = False
        i += 1
    return "=" + "".join(out).strip()


def validate_excel_formula(formula: str, valid_sheets: Optional[set[str]] = None) -> str:
    """Validate and normalize Excel formula syntax, parentheses, sheet references, and allowed functions."""
    cleaned = formula.strip()
    if not cleaned.startswith("="):
        raise ValueError(f"Excel formula must start with '=': {formula}")
    if len(cleaned) < 2:
        raise ValueError("Excel formula cannot be empty after '='.")

    cleaned = _clean_formula_whitespace(cleaned)
    stripped = _strip_string_literals(cleaned[1:])
    if "{" in stripped or "}" in stripped:
        raise ValueError(f"Unresolved template placeholder in formula: {cleaned}")

    depth = 0
    for ch in stripped:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth < 0:
                raise ValueError(f"Unmatched closing parenthesis in formula: {cleaned}")
    if depth != 0:
        raise ValueError(f"Unclosed parenthesis in formula: {cleaned}")

    for match in FUNC_CALL_RE.finditer(stripped):
        func_name = match.group(1).upper().removeprefix("_XLFN.")
        if func_name not in ALLOWED_EXCEL_FUNCTIONS:
            raise ValueError(f"Unsupported or disallowed Excel function '{func_name}' in formula: {cleaned}")

    for match in SHEET_REF_RE.finditer(stripped):
        quoted_sheet, plain_sheet, col_str, row_str = match.groups()
        target_sheet = (quoted_sheet or plain_sheet or "").replace("''", "'")
        if valid_sheets is not None and target_sheet not in valid_sheets:
            raise ValueError(f"Formula references unknown worksheet '{target_sheet}': {cleaned}")
        col_idx = column_index_from_string(col_str.upper())
        if col_idx < 1 or col_idx > 16384 or int(row_str) < 1:
            raise ValueError(f"Invalid cell reference '{col_str}{row_str}' in formula: {cleaned}")

    for match in CELL_REF_RE.finditer(stripped):
        col_str, row_str = match.groups()
        col_idx = column_index_from_string(col_str.upper())
        if col_idx < 1 or col_idx > 16384 or int(row_str) < 1:
            raise ValueError(f"Invalid cell reference '{col_str}{row_str}' in formula: {cleaned}")

    normalized_body = _rewrite_xlookup_and_xlfn(cleaned[1:])
    return _clean_formula_whitespace("=" + normalized_body)


def _replace_outside_quotes(template: str, replacer) -> str:
    """Apply placeholder replacement only outside Excel string literals."""
    out: list[str] = []
    in_quotes = False
    i = 0
    buf: list[str] = []

    def _flush_buf() -> None:
        if buf:
            out.append(PLACEHOLDER_RE.sub(replacer, "".join(buf)))
            buf.clear()

    while i < len(template):
        ch = template[i]
        if ch == '"':
            if in_quotes and i + 1 < len(template) and template[i + 1] == '"':
                out.append('""')
                i += 2
                continue
            if not in_quotes:
                _flush_buf()
                in_quotes = True
                out.append('"')
            else:
                in_quotes = False
                out.append('"')
        elif in_quotes:
            out.append(ch)
        else:
            buf.append(ch)
        i += 1

    if in_quotes:
        raise ValueError(f"Unclosed double quote in formula template: {template}")
    _flush_buf()
    return "".join(out)


A1_OR_RANGE_RE = re.compile(
    r"^(?:(?:'([^']+)'|([A-Za-z0-9_ ]+))!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$"
)


def _split_sheet_prefix(
    raw: str,
    workbook_data: WorkbookData,
    default_sheet: str,
) -> tuple[str, str, bool]:
    """Split 'Sheet!target' or 'Sheet.target' if the prefix matches a known worksheet."""
    for sep in ("!", "."):
        if sep in raw:
            maybe_sheet, maybe_target = raw.split(sep, 1)
            clean_sheet = maybe_sheet.strip().strip("'")
            for s_name in workbook_data.profile.sheet_names:
                if s_name.casefold() == clean_sheet.casefold():
                    return s_name, maybe_target.strip(), True
    return default_sheet, raw.strip(), False


def _resolve_col_endpoint(col_ref: str, letters_map: dict[str, str]) -> str:
    ref = col_ref.strip().lstrip("$")
    if ref.casefold().startswith("column_"):
        candidate = ref[7:].upper()
        if re.fullmatch(r"[A-Za-z]{1,3}", candidate):
            return candidate
    if ref.casefold().startswith("column "):
        candidate = ref[7:].strip().upper()
        if re.fullmatch(r"[A-Za-z]{1,3}", candidate):
            return candidate
    for name, letter in letters_map.items():
        if name == ref or name.casefold() == ref.casefold():
            return letter
    upper = ref.upper()
    if upper in letters_map.values() or re.fullmatch(r"[A-Za-z]{1,3}", upper):
        return upper
    raise ValueError(f"Unknown column '{col_ref}' in formula template.")


def _resolve_range_token(
    token: str,
    workbook_data: WorkbookData,
    active_sheet: str,
    augmented_letters: dict[str, str],
) -> str:
    base = token[:-6] if token.endswith("_range") else token
    target_sheet, col_expr, has_sheet_prefix = _split_sheet_prefix(base, workbook_data, active_sheet)

    letters_map = augmented_letters if target_sheet == active_sheet else workbook_data.column_letters.get(target_sheet, {})
    sheet_prof = workbook_data.profile.sheets[target_sheet]
    if sheet_prof.is_empty or sheet_prof.first_data_row is None or sheet_prof.last_data_row is None:
        raise ValueError(f"Worksheet '{target_sheet}' has no data rows for range '{token}'.")

    prefix = _format_sheet_prefix(target_sheet) if (has_sheet_prefix and target_sheet != active_sheet) or target_sheet != active_sheet else ""
    abs_mark = "$" if target_sheet != active_sheet else ""

    if ":" in col_expr:
        left_raw, right_raw = col_expr.split(":", 1)
        left_letter = _resolve_col_endpoint(left_raw, letters_map)
        right_letter = _resolve_col_endpoint(right_raw, letters_map)
        return (
            f"{prefix}{abs_mark}{left_letter}{abs_mark}{sheet_prof.first_data_row}"
            f":{abs_mark}{right_letter}{abs_mark}{sheet_prof.last_data_row}"
        )

    col_letter = _resolve_col_letter(col_expr, letters_map)
    return (
        f"{prefix}{abs_mark}{col_letter}{abs_mark}{sheet_prof.first_data_row}"
        f":{abs_mark}{col_letter}{abs_mark}{sheet_prof.last_data_row}"
    )


def _resolve_placeholder_token(
    token: str,
    workbook_data: WorkbookData,
    active_sheet: str,
    augmented_letters: dict[str, str],
    current_row: Optional[int],
) -> str:
    cleaned = token.strip()
    if current_row is not None and cleaned.lower() == "row":
        return str(current_row)

    # Check if the token matches a column name on the active sheet first.
    if current_row is not None:
        for name, letter in augmented_letters.items():
            if name == cleaned or name.casefold() == cleaned.casefold():
                return f"{letter}{current_row}"

    # Direct A1 / A1:B5 cell or range reference (with optional Sheet! prefix).
    a1_match = A1_OR_RANGE_RE.match(cleaned)
    if a1_match:
        quoted_s, plain_s, cell_part = a1_match.groups()
        raw_sheet = (quoted_s or plain_s or "").strip()
        if raw_sheet:
            for s_name in workbook_data.profile.sheet_names:
                if s_name.casefold() == raw_sheet.casefold():
                    prefix = _format_sheet_prefix(s_name) if s_name != active_sheet else ""
                    return f"{prefix}{cell_part}"
        else:
            return cell_part

    # Explicit _range or multi-column range or cross-sheet reference.
    if cleaned.endswith("_range") or ":" in cleaned or "!" in cleaned or "." in cleaned:
        target_sheet, _, has_sheet = _split_sheet_prefix(cleaned, workbook_data, active_sheet)
        if cleaned.endswith("_range") or ":" in cleaned or (has_sheet and target_sheet != active_sheet):
            return _resolve_range_token(cleaned, workbook_data, active_sheet, augmented_letters)

    if current_row is not None:
        col_letter = _resolve_col_letter(cleaned, augmented_letters)
        return f"{col_letter}{current_row}"

    return _resolve_range_token(f"{cleaned}_range", workbook_data, active_sheet, augmented_letters)


def resolve_formula_plan(
    workbook_data: WorkbookData,
    plan: AgentPlan,
    default_sheet: Optional[str] = None,
) -> FormulaPlanResult:
    """Resolve and validate formula columns and summary KPI formulas for a sheet."""
    sheet_name = resolve_sheet_name(workbook_data, plan.sheet_name, default_sheet)
    sheet_prof = workbook_data.profile.sheets[sheet_name]
    row_numbers = workbook_data.row_maps.get(sheet_name, [])
    valid_sheets = set(workbook_data.profile.sheet_names)

    # Start with existing column letters, and allocate letters for newly added columns in sequence.
    augmented_letters = dict(workbook_data.column_letters.get(sheet_name, {}))
    next_col_idx = sheet_prof.column_count + 1

    resolved_columns: list[ResolvedFormulaColumn] = []
    warnings: list[str] = []

    for col_spec in plan.formula_columns:
        col_name = col_spec.target_column_name.strip()
        if not col_name:
            raise ValueError("Formula target column name cannot be empty.")

        existing_letter: Optional[str] = None
        for existing_name, letter in augmented_letters.items():
            if existing_name.casefold() == col_name.casefold():
                existing_letter = letter
                col_name = existing_name
                break

        if existing_letter is None:
            existing_letter = get_column_letter(next_col_idx)
            next_col_idx += 1
            augmented_letters[col_name] = existing_letter

        template = col_spec.expression_template.strip()
        if not template.startswith("="):
            template = f"={template}"

        row_formulas: dict[int, str] = {}
        for excel_row in row_numbers:
            def _row_replacer(match: re.Match[str], current_row: int = excel_row) -> str:
                return _resolve_placeholder_token(
                    match.group(1),
                    workbook_data,
                    sheet_name,
                    augmented_letters,
                    current_row=current_row,
                )

            expr = _replace_outside_quotes(template, _row_replacer)
            validated = validate_excel_formula(expr, valid_sheets=valid_sheets)
            row_formulas[excel_row] = validated

        if not row_formulas:
            warnings.append(f"No data rows found in '{sheet_name}' to populate '{col_name}'.")

        resolved_columns.append(
            ResolvedFormulaColumn(
                column_name=col_name,
                column_letter=existing_letter,
                row_formulas=row_formulas,
                number_format=col_spec.number_format,
            )
        )

    resolved_summaries: list[ResolvedSummaryFormula] = []
    for sum_spec in plan.summary_formulas:
        template = sum_spec.formula_template.strip()
        if not template.startswith("="):
            template = f"={template}"

        def _summary_replacer(match: re.Match[str]) -> str:
            return _resolve_placeholder_token(
                match.group(1),
                workbook_data,
                sheet_name,
                augmented_letters,
                current_row=None,
            )

        expr = _replace_outside_quotes(template, _summary_replacer)
        validated = validate_excel_formula(expr, valid_sheets=valid_sheets)
        resolved_summaries.append(
            ResolvedSummaryFormula(
                label=sum_spec.label.strip() or "Summary",
                formula=validated,
                number_format=sum_spec.number_format,
            )
        )

    return FormulaPlanResult(
        sheet_name=sheet_name,
        columns=resolved_columns,
        summaries=resolved_summaries,
        warnings=warnings,
    )
