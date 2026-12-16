from __future__ import annotations

import csv
import io
from pathlib import Path

from review_store import ReviewEntry, append_review, load_reviews, reviews_to_csv_bytes


def test_append_and_load_reviews(tmp_path: Path) -> None:
    log_path = tmp_path / "review_logs.jsonl"
    assert load_reviews(log_path) == []

    first = ReviewEntry(
        tester_name="Alice",
        workbook_name="practice.xlsx",
        active_sheet="Sales",
        question="Total amount by product",
        intent="QUERY",
        rating="thumbs_up",
        comment="Worked accurately",
        agent_message="Computed 3 rows.",
        plan_json={"intent": "QUERY"},
    )
    second = ReviewEntry(
        tester_name="Bob",
        workbook_name="practice.xlsx",
        active_sheet="Sales",
        question="Add tax column",
        intent="FORMULA",
        rating="thumbs_down",
        comment="Used wrong rate",
        error="Column missing",
    )

    append_review(first, log_path=log_path)
    append_review(second, log_path=log_path)

    loaded = load_reviews(log_path)
    assert len(loaded) == 2
    # Newest first
    assert loaded[0].tester_name == "Bob"
    assert loaded[0].rating == "thumbs_down"
    assert loaded[0].error == "Column missing"
    assert loaded[1].tester_name == "Alice"
    assert loaded[1].plan_json == {"intent": "QUERY"}


def test_reviews_to_csv_bytes() -> None:
    entry = ReviewEntry(
        tester_name="Tester",
        workbook_name="book.xlsx",
        active_sheet="Sheet1",
        question="Sum revenue",
        intent="QUERY",
        rating="thumbs_up",
        comment="Good",
        plan_json={"intent": "QUERY", "limit": 5},
    )
    csv_bytes = reviews_to_csv_bytes([entry])
    rows = list(csv.DictReader(io.StringIO(csv_bytes.decode("utf-8"))))
    assert len(rows) == 1
    assert rows[0]["tester_name"] == "Tester"
    assert rows[0]["rating"] == "thumbs_up"
    assert '"limit": 5' in rows[0]["plan_json"]
