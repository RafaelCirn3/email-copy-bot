"""Shared utility helpers for the Outlook exporter."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, time, timezone
from pathlib import Path
from typing import Any, Iterable

import re


def ensure_directory(path: Path) -> Path:
    """Create a directory when it does not already exist."""

    path.mkdir(parents=True, exist_ok=True)
    return path


def sanitize_filename(value: str, fallback: str = "item") -> str:
    """Return a Windows-safe filename or directory name."""

    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value).strip().strip(".")
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned or fallback


def normalize_text(value: Any) -> str:
    """Convert a Graph value to a normalized string."""

    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, (list, tuple, set)):
        return "; ".join(normalize_text(item) for item in value if item is not None)
    return str(value)


def join_name_email(value: dict[str, Any] | None) -> str:
    """Format a Graph recipient or sender object as a readable string."""

    if not value:
        return ""
    email = value.get("emailAddress", {}) if isinstance(value, dict) else {}
    name = normalize_text(email.get("name"))
    address = normalize_text(email.get("address"))
    if name and address:
        return f"{name} <{address}>"
    return name or address


def join_recipients(values: Iterable[dict[str, Any]] | None) -> str:
    """Format a recipient collection into a semicolon-separated string."""

    if not values:
        return ""
    return "; ".join(join_name_email(item) for item in values if item)


def to_utc_iso(value: str | None) -> str:
    """Normalize a Graph datetime value for spreadsheet output."""

    if not value:
        return ""
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return value
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc).isoformat()


def parse_date(value: str | None, is_end: bool = False) -> datetime | None:
    """Parse an optional date or datetime string into a timezone-aware datetime."""

    if not value:
        return None
    parsed: datetime
    if len(value) == 10:
        parsed_date = date.fromisoformat(value)
        parsed_time = time.max if is_end else time.min
        parsed = datetime.combine(parsed_date, parsed_time)
    else:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def message_datetime(message: dict[str, Any]) -> datetime | None:
    """Return the best available datetime for filtering a message."""

    candidates = (
        message.get("receivedDateTime"),
        message.get("sentDateTime"),
        message.get("createdDateTime"),
    )
    for candidate in candidates:
        if not candidate:
            continue
        try:
            parsed = datetime.fromisoformat(candidate.replace("Z", "+00:00"))
        except ValueError:
            continue
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return parsed.astimezone(timezone.utc)
    return None


def within_date_range(
    message: dict[str, Any],
    start: datetime | None,
    end: datetime | None,
) -> bool:
    """Check whether a message is within the configured date range."""

    value = message_datetime(message)
    if value is None:
        return True
    if start and value < start:
        return False
    if end and value > end:
        return False
    return True


@dataclass(slots=True)
class ProgressState:
    """Track the current progress counters for logging and reporting."""

    total: int | None = None
    processed: int = 0

    @property
    def remaining(self) -> int | None:
        if self.total is None:
            return None
        return max(self.total - self.processed, 0)
