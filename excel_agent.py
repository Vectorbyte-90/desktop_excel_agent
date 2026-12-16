from __future__ import annotations

import os
from getpass import getpass
from pathlib import Path
from typing import Any, Optional

from google.genai import errors
from pydantic import ValidationError

from agent_core import AgentTurnOutput, ExcelAgentSession, create_genai_client
from exporter import default_export_path
from schemas import ExportResult, FormulaPlanResult, PivotResult, QueryResult


def _format_cell(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, int):
        return f"{val:,}"
    if isinstance(val, float):
        return f"{val:,.2f}" if not val.is_integer() else f"{int(val):,}"
    return str(val)


def _print_table(columns: list[str], rows: list[dict[str, Any]], max_rows: int = 25) -> None:
    display_rows = rows[:max_rows]
    widths = {col: len(col) for col in columns}
    formatted_rows: list[dict[str, str]] = []
    for row in display_rows:
        f_row = {col: _format_cell(row.get(col)) for col in columns}
        for col, text in f_row.items():
            widths[col] = min(max(widths[col], len(text)), 40)
        formatted_rows.append(f_row)

    header_line = " | ".join(col.ljust(widths[col])[: widths[col]] for col in columns)
    sep_line = "-+-".join("-" * widths[col] for col in columns)
    print(header_line)
    print(sep_line)
    for f_row in formatted_rows:
        print(" | ".join(f_row[col].ljust(widths[col])[: widths[col]] for col in columns))

    if len(rows) > max_rows:
        print(f"... showing {max_rows} of {len(rows)} rows (export to .xlsx to view all).")


def print_query_result(result: QueryResult, max_rows: int = 25) -> None:
    if result.applied_filters:
        print("Filters:", "; ".join(result.applied_filters))

    if not result.rows:
        print(result.summary_text)
        return

    _print_table(result.columns, result.rows, max_rows=max_rows)
    if result.totals:
        total_parts = [f"{col}: {_format_cell(val)}" for col, val in result.totals.items()]
        print("Totals -> " + " | ".join(total_parts))


def print_pivot_result(result: PivotResult, max_rows: int = 25) -> None:
    print(result.summary_text)
    if result.applied_filters:
        print("Filters:", "; ".join(result.applied_filters))
    if not result.rows:
        return
    _print_table(result.columns, result.rows, max_rows=max_rows)
    for warn in result.warnings:
        print(f"Note: {warn}")


def print_formula_result(result: FormulaPlanResult) -> None:
    if result.columns:
        print(f"Prepared {len(result.columns)} formula column(s) on '{result.sheet_name}':")
        for col in result.columns:
            sample = next(iter(col.row_formulas.values()), "(no rows)")
            print(f"  - {col.column_letter} ({col.column_name}): {sample}")
    if result.summaries:
        print("Summary formulas:")
        for s in result.summaries:
            print(f"  - {s.label}: {s.formula}")
    for warn in result.warnings:
        print(f"Warning: {warn}")


def print_export_result(result: ExportResult) -> None:
    status = "verified" if result.verified else "unverified"
    chart_note = f"; chart: '{result.chart_title}'" if result.chart_added else ""
    print(
        f"Exported '{result.output_path}' ({status}; sheets: {', '.join(result.sheets_written)}; "
        f"formula cells: {result.formula_cells_count}{chart_note})"
    )
    for warn in result.warnings:
        print(f"Warning: {warn}")


def print_turn_output(output: AgentTurnOutput) -> None:
    if output.query_result is not None:
        print_query_result(output.query_result)
    elif output.pivot_result is not None:
        print_pivot_result(output.pivot_result)
    elif output.formula_result is not None:
        print_formula_result(output.formula_result)
    elif output.message:
        print(output.message)

    if output.export_result is not None:
        print_export_result(output.export_result)


def print_help() -> None:
    print(
        "\nCommands:\n"
        "  <question>      Ask a natural-language question, filter, formula, pivot, or chart request\n"
        "  inspect         Show detected sheets, headers, column letters, and types\n"
        "  sheet <name>    Switch the active worksheet\n"
        "  header <row>    Override the header row for the active sheet and reload\n"
        "  export [path]   Export the last query, pivot, or formula result to .xlsx\n"
        "  help            Show this command list\n"
        "  exit            Quit the session\n"
    )


def main() -> None:
    raw_path = input("Excel file [practice.xlsx]: ").strip().strip('"')
    file_path = raw_path or "practice.xlsx"

    try:
        session = ExcelAgentSession(file_path)
    except (OSError, ValueError) as error:
        raise SystemExit(f"Could not open workbook: {error}")

    print("\n" + session.profile.to_prompt_context())

    non_empty_sheets = [
        name for name in session.profile.sheet_names if not session.profile.sheets[name].is_empty
    ]
    if len(non_empty_sheets) > 1:
        chosen = input(f"\nActive worksheet [{session.active_sheet}]: ").strip()
        if chosen:
            try:
                session.set_active_sheet(chosen)
            except ValueError as error:
                raise SystemExit(str(error))

    env_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if env_key:
        print("Using GEMINI_API_KEY from environment.")
        api_key = env_key
    else:
        api_key = getpass("Paste your Gemini API key: ").strip()

    try:
        session.client = create_genai_client(api_key=api_key)
    except ValueError as error:
        raise SystemExit(str(error))

    print_help()

    while True:
        prompt_label = session.active_sheet or Path(file_path).name
        try:
            user_input = input(f"[{prompt_label}] > ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\nSession ended.")
            break

        if not user_input:
            continue

        lower = user_input.lower()
        if lower in ("exit", "quit"):
            print("Session ended.")
            break
        if lower == "help":
            print_help()
            continue
        if lower == "inspect":
            print("\n" + session.profile.to_prompt_context() + "\n")
            continue
        if lower.startswith("sheet "):
            target = user_input[6:].strip()
            try:
                prof = session.set_active_sheet(target)
                print(f"Switched active sheet to '{prof.name}' ({prof.row_count} rows).")
            except ValueError as error:
                print(f"Error: {error}")
            continue
        if lower.startswith("header "):
            raw_row = user_input[7:].strip()
            try:
                row_num = int(raw_row)
                if not session.active_sheet:
                    print("No active sheet selected.")
                    continue
                session.reload(header_row_overrides={session.active_sheet: row_num})
                print(f"Reloaded '{session.active_sheet}' with header row {row_num}.")
                print(session.profile.to_prompt_context())
            except ValueError as error:
                print(f"Error: {error}")
            continue
        if lower == "export" or lower.startswith("export "):
            out_arg: Optional[str] = user_input[7:].strip().strip('"') or None
            target = out_arg or default_export_path(session.workbook_path)
            try:
                exp_res = session.export_latest(target)
                print_export_result(exp_res)
            except (ValueError, OSError) as error:
                print(f"Export failed: {error}")
            continue

        print("Thinking...", flush=True)
        try:
            output = session.handle_question(user_input)
            print_turn_output(output)
        except errors.APIError as error:
            print(f"Gemini returned an error ({error.code}). Please try again.")
        except (ValidationError, ValueError, OSError) as error:
            print(f"Could not complete request: {error}")


if __name__ == "__main__":
    main()
