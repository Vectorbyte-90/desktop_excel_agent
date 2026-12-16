from __future__ import annotations

import csv
import io
import json
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Literal, Optional

from pydantic import BaseModel, Field


DEFAULT_REVIEW_LOG_PATH = Path(__file__).resolve().parent / "review_logs.jsonl"


class ReviewEntry(BaseModel):
    """A single tester review/feedback record for an agent turn."""

    review_id: str = Field(default_factory=lambda: uuid.uuid4().hex[:8])
    timestamp: str = Field(default_factory=lambda: datetime.now(timezone.utc).isoformat())
    tester_name: str = "Anonymous"
    workbook_name: str
    active_sheet: str = ""
    question: str
    intent: str = ""
    rating: Literal["thumbs_up", "thumbs_down"]
    comment: str = ""
    agent_message: str = ""
    plan_json: dict[str, Any] = Field(default_factory=dict)
    error: Optional[str] = None


def append_review(entry: ReviewEntry, log_path: Path = DEFAULT_REVIEW_LOG_PATH) -> None:
    """Append a review entry as a single JSON line."""
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("a", encoding="utf-8") as fh:
        fh.write(entry.model_dump_json() + "\n")


def load_reviews(log_path: Path = DEFAULT_REVIEW_LOG_PATH) -> list[ReviewEntry]:
    """Load all review entries from the JSONL log file (newest first)."""
    if not log_path.exists():
        return []
    entries: list[ReviewEntry] = []
    with log_path.open("r", encoding="utf-8") as fh:
        for line in fh:
            stripped = line.strip()
            if not stripped:
                continue
            entries.append(ReviewEntry.model_validate_json(stripped))
    entries.reverse()
    return entries


def reviews_to_csv_bytes(entries: list[ReviewEntry]) -> bytes:
    """Serialize review entries to UTF-8 CSV bytes for download."""
    buf = io.StringIO()
    fieldnames = [
        "review_id",
        "timestamp",
        "tester_name",
        "workbook_name",
        "active_sheet",
        "rating",
        "intent",
        "question",
        "comment",
        "agent_message",
        "error",
        "plan_json",
    ]
    writer = csv.DictWriter(buf, fieldnames=fieldnames)
    writer.writeheader()
    for entry in entries:
        row = entry.model_dump()
        row["plan_json"] = json.dumps(row["plan_json"], ensure_ascii=False)
        writer.writerow(row)
    return buf.getvalue().encode("utf-8")
