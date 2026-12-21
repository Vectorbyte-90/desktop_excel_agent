from __future__ import annotations

import os
import shutil
import tempfile
import time
import uuid
from pathlib import Path
from typing import Any, Optional

import pandas as pd
import streamlit as st
from google.genai import errors
from pydantic import ValidationError

from agent_core import DEFAULT_MODEL, AgentTurnOutput, ExcelAgentSession, create_genai_client
from exporter import default_export_path
from review_store import (
    DEFAULT_REVIEW_LOG_PATH,
    ReviewEntry,
    append_review,
    load_reviews,
    reviews_to_csv_bytes,
)

SAMPLE_WORKBOOK_PATH = Path(__file__).resolve().parent / "practice.xlsx"

EXAMPLE_PROMPTS = [
    "Show total Amount by Product",
    "Create a pivot table of Amount by Region",
    "Show rows where Amount > 1000",
    "Complete any blank columns with Excel formulas",
]


def get_gemini_api_key() -> str | None:
    if "GEMINI_API_KEY" in st.secrets:
        return st.secrets["GEMINI_API_KEY"]
    return os.getenv("GEMINI_API_KEY")

api_key = get_gemini_api_key()
if not api_key:
    st.error("App API key is not configured yet.")
    st.stop()


def _init_session_state() -> None:
    if "work_dir" not in st.session_state:
        st.session_state.work_dir = tempfile.mkdtemp(prefix="excel_agent_ui_")
    if "turns" not in st.session_state:
        st.session_state.turns = []
    if "submitted_reviews" not in st.session_state:
        st.session_state.submitted_reviews = {}
    if "workbook_source_id" not in st.session_state:
        st.session_state.workbook_source_id = None
    if "agent_session" not in st.session_state:
        st.session_state.agent_session = None


def _stage_workbook(uploaded_file: Any) -> tuple[Path, str, str]:
    """Copy uploaded file or sample workbook into the session's isolated temp directory."""
    work_dir = Path(st.session_state.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)

    if uploaded_file is not None:
        safe_name = Path(uploaded_file.name).name
        dest = work_dir / safe_name
        dest.write_bytes(uploaded_file.getvalue())
        source_id = f"upload:{safe_name}:{len(uploaded_file.getvalue())}"
        return dest, safe_name, source_id

    if not SAMPLE_WORKBOOK_PATH.exists():
        raise FileNotFoundError(f"Sample workbook not found at {SAMPLE_WORKBOOK_PATH}")

    dest = work_dir / SAMPLE_WORKBOOK_PATH.name
    if not dest.exists():
        shutil.copy2(SAMPLE_WORKBOOK_PATH, dest)
    return dest, SAMPLE_WORKBOOK_PATH.name, f"sample:{SAMPLE_WORKBOOK_PATH.name}"


def _load_or_refresh_session(
    workbook_path: Path,
    source_id: str,
    api_key: str,
    model_name: str,
) -> ExcelAgentSession:
    if st.session_state.agent_session is None or st.session_state.workbook_source_id != source_id:
        session = ExcelAgentSession(workbook_path, model=model_name)
        st.session_state.agent_session = session
        st.session_state.workbook_source_id = source_id
        st.session_state.turns = []
        st.session_state.submitted_reviews = {}
    else:
        session = st.session_state.agent_session
        session.model = model_name

    if api_key:
        if session.client is None or getattr(session, "_configured_api_key", None) != api_key:
            session.client = create_genai_client(api_key=api_key)
            session._configured_api_key = api_key  # type: ignore[attr-defined]
    else:
        session.client = None
        session._configured_api_key = None  # type: ignore[attr-defined]

    return session


def _read_export_bytes(export_path_str: Optional[str]) -> Optional[bytes]:
    if not export_path_str:
        return None
    p = Path(export_path_str)
    if p.exists() and p.is_file():
        return p.read_bytes()
    return None


def _render_data_cleaning_status(session: ExcelAgentSession) -> None:
    st.subheader("Data Cleaning")
    st.success("Automatic cleaning enabled")

    active_profile = (
        session.profile.sheets.get(session.active_sheet)
        if session.active_sheet
        else None
    )
    if active_profile is None:
        st.caption("No usable worksheet is selected.")
        return

    active_df = session.workbook_data.get_df(session.active_sheet)
    blank_count = int(active_df.isna().sum().sum())
    c1, c2 = st.columns(2)
    c1.metric("Data Rows", active_profile.row_count)
    c2.metric("Blank Cells", blank_count)

    with st.expander("Cleaning details", expanded=False):
        st.caption(
            "Applied automatically while loading the workbook: blank rows removed, "
            "header names normalized, surrounding text whitespace trimmed, and "
            "currency/numeric values parsed."
        )
        st.write(
            f"Detected header row: **{active_profile.header_row}** · "
            f"Columns: **{active_profile.column_count}**"
        )
        if active_profile.warnings:
            for warning in active_profile.warnings:
                st.warning(warning)
        else:
            st.caption("No mixed-type or formula-cache warnings detected.")


def _run_question(session: ExcelAgentSession, question: str, workbook_name: str) -> None:
    turn_id = uuid.uuid4().hex[:8]
    started = time.perf_counter()
    try:
        output: AgentTurnOutput = session.handle_question(question)
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        export_bytes = (
            _read_export_bytes(output.export_result.output_path)
            if output.export_result is not None
            else None
        )
        export_filename = (
            Path(output.export_result.output_path).name
            if output.export_result is not None
            else None
        )
        st.session_state.turns.append(
            {
                "turn_id": turn_id,
                "question": question,
                "workbook_name": workbook_name,
                "active_sheet": session.active_sheet or "",
                "output": output,
                "export_bytes": export_bytes,
                "export_filename": export_filename,
                "error": None,
                "elapsed_ms": elapsed_ms,
            }
        )
    except (errors.APIError, ValidationError, ValueError, OSError, RuntimeError) as exc:
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        st.session_state.turns.append(
            {
                "turn_id": turn_id,
                "question": question,
                "workbook_name": workbook_name,
                "active_sheet": session.active_sheet or "",
                "output": None,
                "export_bytes": None,
                "export_filename": None,
                "error": str(exc),
                "elapsed_ms": elapsed_ms,
            }
        )


def _render_turn_output(turn: dict[str, Any], session: ExcelAgentSession) -> None:
    output: Optional[AgentTurnOutput] = turn["output"]
    error: Optional[str] = turn["error"]

    if error:
        st.error(f"Agent error: {error}")
    elif output is not None:
        if output.message:
            st.markdown(output.message)

        if output.query_result is not None:
            qr = output.query_result
            if qr.applied_filters:
                st.caption("Filters: " + " | ".join(qr.applied_filters))
            if qr.rows:
                df = pd.DataFrame(qr.rows, columns=qr.columns)
                st.dataframe(df, use_container_width=True, hide_index=True)
            if qr.totals:
                cols = st.columns(min(len(qr.totals), 4))
                for idx, (col_name, val) in enumerate(qr.totals.items()):
                    cols[idx % len(cols)].metric(label=f"Total {col_name}", value=f"{val:,.2f}" if isinstance(val, float) and not val.is_integer() else f"{int(val):,}")

        elif output.pivot_result is not None:
            pr = output.pivot_result
            if pr.applied_filters:
                st.caption("Filters: " + " | ".join(pr.applied_filters))
            if pr.rows:
                df = pd.DataFrame(pr.rows, columns=pr.columns)
                st.dataframe(df, use_container_width=True, hide_index=True)
            for warn in pr.warnings:
                st.warning(warn)

        elif output.formula_result is not None:
            fr = output.formula_result
            if fr.columns:
                formula_rows = [
                    {
                        "Column": col.column_letter,
                        "Name": col.column_name,
                        "Sample Formula": next(iter(col.row_formulas.values()), "(no rows)"),
                        "Rows": len(col.row_formulas),
                    }
                    for col in fr.columns
                ]
                st.dataframe(pd.DataFrame(formula_rows), use_container_width=True, hide_index=True)
            if fr.summaries:
                summary_rows = [{"Label": s.label, "Formula": s.formula} for s in fr.summaries]
                st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)
            for warn in fr.warnings:
                st.warning(warn)

        if output.export_result is not None:
            er = output.export_result
            status = "verified" if er.verified else "unverified"
            chart_note = f" · Chart: {er.chart_title}" if er.chart_added else ""
            st.caption(
                f"Exported ({status}) · Sheets: {', '.join(er.sheets_written)} · "
                f"Formula cells: {er.formula_cells_count}{chart_note}"
            )
            if turn.get("export_bytes") and turn.get("export_filename"):
                st.download_button(
                    label=f"Download {turn['export_filename']}",
                    data=turn["export_bytes"],
                    file_name=turn["export_filename"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"dl_{turn['turn_id']}",
                )
            for warn in er.warnings:
                st.warning(warn)

        with st.expander(f"How it worked (AgentPlan · {turn['elapsed_ms']} ms)", expanded=False):
            st.json(output.plan.model_dump(exclude_none=True))


def _render_review_box(turn: dict[str, Any], tester_name: str) -> None:
    turn_id = turn["turn_id"]
    submitted = st.session_state.submitted_reviews.get(turn_id)
    if submitted:
        badge = "👍 Works well" if submitted["rating"] == "thumbs_up" else "👎 Needs fix"
        note = f" — \"{submitted['comment']}\"" if submitted["comment"] else ""
        st.caption(f"Review saved: {badge}{note}")
        return

    output: Optional[AgentTurnOutput] = turn["output"]
    with st.expander("📝 Leave review / feedback on this response", expanded=False):
        with st.form(key=f"review_form_{turn_id}", clear_on_submit=False):
            rating_choice = st.radio(
                "How did the agent perform?",
                options=["👍 Works well", "👎 Needs fix"],
                horizontal=True,
                key=f"rating_{turn_id}",
            )
            comment = st.text_area(
                "Review notes (what worked, what was wrong, or what should change)",
                placeholder="e.g., Picked the wrong column, or formula worked as expected.",
                height=70,
                key=f"comment_{turn_id}",
            )
            submitted_btn = st.form_submit_button("Save Review")
            if submitted_btn:
                rating_val = "thumbs_up" if rating_choice.startswith("👍") else "thumbs_down"
                entry = ReviewEntry(
                    tester_name=tester_name.strip() or "Anonymous",
                    workbook_name=turn["workbook_name"],
                    active_sheet=turn["active_sheet"],
                    question=turn["question"],
                    intent=output.plan.intent if output is not None else "ERROR",
                    rating=rating_val,
                    comment=comment.strip(),
                    agent_message=(output.message or "") if output is not None else "",
                    plan_json=output.plan.model_dump(exclude_none=True) if output is not None else {},
                    error=turn["error"],
                )
                append_review(entry)
                st.session_state.submitted_reviews[turn_id] = {
                    "rating": rating_val,
                    "comment": comment.strip(),
                }
                st.rerun()


def _render_review_logs_tab() -> None:
    st.subheader("Collected Tester Reviews")
    entries = load_reviews()
    if not entries:
        st.info("No reviews logged yet. Test the agent in the first tab and submit feedback on any response.")
        return

    total = len(entries)
    thumbs_up = sum(1 for e in entries if e.rating == "thumbs_up")
    thumbs_down = total - thumbs_up

    c1, c2, c3 = st.columns(3)
    c1.metric("Total Reviews", total)
    c2.metric("👍 Works Well", thumbs_up)
    c3.metric("👎 Needs Fix", thumbs_down)

    filter_choice = st.selectbox(
        "Filter by rating",
        options=["All", "👎 Needs fix only", "👍 Works well only"],
    )
    filtered = entries
    if filter_choice == "👎 Needs fix only":
        filtered = [e for e in entries if e.rating == "thumbs_down"]
    elif filter_choice == "👍 Works well only":
        filtered = [e for e in entries if e.rating == "thumbs_up"]

    dl1, dl2 = st.columns(2)
    with dl1:
        if DEFAULT_REVIEW_LOG_PATH.exists():
            st.download_button(
                "Download review_logs.jsonl",
                data=DEFAULT_REVIEW_LOG_PATH.read_bytes(),
                file_name="review_logs.jsonl",
                mime="application/x-ndjson",
            )
    with dl2:
        st.download_button(
            "Download review_logs.csv",
            data=reviews_to_csv_bytes(entries),
            file_name="review_logs.csv",
            mime="text/csv",
        )

    table_rows = [
        {
            "Time (UTC)": e.timestamp[:19].replace("T", " "),
            "Tester": e.tester_name,
            "Rating": "👍" if e.rating == "thumbs_up" else "👎",
            "Workbook": e.workbook_name,
            "Sheet": e.active_sheet,
            "Intent": e.intent,
            "Question": e.question,
            "Comment": e.comment,
        }
        for e in filtered
    ]
    st.dataframe(pd.DataFrame(table_rows), use_container_width=True, hide_index=True)

    st.markdown("#### Inspect Individual Reviews")
    for e in filtered[:25]:
        icon = "👍" if e.rating == "thumbs_up" else "👎"
        header = f"{icon} [{e.tester_name}] {e.question[:80]} ({e.intent})"
        with st.expander(header, expanded=False):
            st.write(f"**Workbook:** `{e.workbook_name}` · **Sheet:** `{e.active_sheet}` · **Time:** `{e.timestamp}`")
            if e.comment:
                st.write(f"**Tester comment:** {e.comment}")
            if e.agent_message:
                st.write(f"**Agent message:** {e.agent_message}")
            if e.error:
                st.error(f"Error: {e.error}")
            if e.plan_json:
                st.json(e.plan_json)


def main() -> None:
    st.set_page_config(
        page_title="Excel AI Agent — Test & Review",
        page_icon="📊",
        layout="wide",
    )
    _init_session_state()

    st.title("📊 Excel AI Agent — Testing & Review")
    st.caption("Test natural-language Excel queries, formulas, pivots, and charts, inspect the generated plan, and log review feedback.")

    host_key = _get_host_api_key()

    with st.sidebar:
        st.header("Test Setup")
        tester_name = st.text_input("Tester Name", value="Anonymous", help="Recorded with your review feedback.")

        if host_key:
            st.success("Host GEMINI_API_KEY is configured.")
            override_key = st.text_input("Override Gemini API Key (optional)", type="password")
            effective_key = override_key.strip() or host_key
        else:
            effective_key = st.text_input(
                "Gemini API Key",
                type="password",
                help="Required unless GEMINI_API_KEY is set on the host.",
            ).strip()

        model_name = st.text_input("Gemini Model", value=DEFAULT_MODEL)

        st.divider()
        st.subheader("Workbook")
        uploaded_file = st.file_uploader("Upload an .xlsx file (or use sample below)", type=["xlsx"])

        try:
            wb_path, wb_name, source_id = _stage_workbook(uploaded_file)
            session = _load_or_refresh_session(wb_path, source_id, effective_key, model_name.strip() or DEFAULT_MODEL)
        except Exception as exc:
            st.error(f"Failed to load workbook: {exc}")
            return

        sheet_options = session.profile.sheet_names
        if sheet_options:
            current_idx = sheet_options.index(session.active_sheet) if session.active_sheet in sheet_options else 0
            selected_sheet = st.selectbox("Active Worksheet", options=sheet_options, index=current_idx)
            if selected_sheet != session.active_sheet:
                session.set_active_sheet(selected_sheet)

        with st.expander("Header Row Override & Reset", expanded=False):
            current_header = (
                session.profile.sheets[session.active_sheet].header_row
                if session.active_sheet and session.active_sheet in session.profile.sheets
                else 1
            ) or 1
            new_header = st.number_input("Header row (1-based)", min_value=1, value=int(current_header), step=1)
            c_reload, c_reset = st.columns(2)
            with c_reload:
                if st.button("Reload Header"):
                    if session.active_sheet:
                        session.reload(header_row_overrides={session.active_sheet: int(new_header)})
                        st.rerun()
            with c_reset:
                if st.button("Reset Chat"):
                    session.reload()
                    st.session_state.turns = []
                    st.session_state.submitted_reviews = {}
                    st.rerun()

        with st.expander("Detected Workbook Schema", expanded=False):
            st.code(session.profile.to_prompt_context(), language="text")

        st.divider()
        _render_data_cleaning_status(session)

    tab_test, tab_reviews = st.tabs(["💬 Test Agent", "📊 Review Logs"])

    with tab_test:
        if not effective_key:
            st.warning("Enter a Gemini API Key in the sidebar (or set `GEMINI_API_KEY` in environment / Streamlit secrets) to run queries.")

        st.markdown("**Quick sample prompts:**")
        chip_cols = st.columns(len(EXAMPLE_PROMPTS))
        queued_prompt: Optional[str] = None
        for idx, example in enumerate(EXAMPLE_PROMPTS):
            if chip_cols[idx].button(example, key=f"ex_{idx}", disabled=not bool(effective_key)):
                queued_prompt = example

        for turn in st.session_state.turns:
            with st.chat_message("user"):
                st.write(turn["question"])
            with st.chat_message("assistant"):
                _render_turn_output(turn, session)
                _render_review_box(turn, tester_name)

        if st.session_state.turns and session.last_result_kind in ("query", "pivot", "formula"):
            if st.button("Export latest result to .xlsx"):
                try:
                    target = default_export_path(session.workbook_path)
                    exp_res = session.export_latest(target)
                    exp_bytes = _read_export_bytes(exp_res.output_path)
                    if exp_bytes:
                        st.download_button(
                            label=f"Download {Path(exp_res.output_path).name}",
                            data=exp_bytes,
                            file_name=Path(exp_res.output_path).name,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"latest_export_{uuid.uuid4().hex[:6]}",
                        )
                except (ValueError, OSError) as exc:
                    st.error(f"Export failed: {exc}")

        chat_prompt = st.chat_input(
            "Ask a question or request a formula, pivot, chart, or export...",
            disabled=not bool(effective_key),
        )

        active_prompt = queued_prompt or chat_prompt
        if active_prompt:
            with st.spinner("Thinking..."):
                _run_question(session, active_prompt, wb_name)
            st.rerun()

    with tab_reviews:
        _render_review_logs_tab()


if __name__ == "__main__":
    main()
