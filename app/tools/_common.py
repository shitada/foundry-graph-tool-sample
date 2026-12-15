"""Shared helpers for normalizing and trimming Microsoft Graph responses for LLM consumption."""

from __future__ import annotations

import html
import re
from datetime import UTC, datetime, timedelta

_TAG_RE = re.compile(r"<[^>]+>")
_WS_RE = re.compile(r"\s+")


def strip_html(raw: str | None, max_chars: int = 500) -> str:
    if not raw:
        return ""
    text = html.unescape(_TAG_RE.sub(" ", raw))
    text = _WS_RE.sub(" ", text).strip()
    return truncate_text(text, max_chars=max_chars)


def truncate_text(text: str | None, max_chars: int = 1000) -> str:
    if not text:
        return ""
    if len(text) <= max_chars:
        return text
    return text[: max_chars - 3].rstrip() + "..."


def parse_iso_datetime(value: str | None) -> datetime | None:
    if not value:
        return None
    normalized = value.strip()
    if normalized.endswith("Z"):
        normalized = normalized[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(normalized)
        if dt.tzinfo is None:
            return dt.replace(tzinfo=UTC)
        return dt.astimezone(UTC)
    except ValueError:
        return None


def default_date_range(
    start_date: str | None,
    end_date: str | None,
    default_days_back: int = 7,
) -> tuple[str, str]:
    """Return ISO-8601 UTC start/end timestamps when caller omits dates."""
    now = datetime.now(UTC)
    if start_date:
        start_iso = start_date if "T" in start_date else f"{start_date}T00:00:00Z"
    else:
        start_iso = (now - timedelta(days=default_days_back)).strftime("%Y-%m-%dT00:00:00Z")

    if end_date:
        end_iso = end_date if "T" in end_date else f"{end_date}T23:59:59Z"
    else:
        end_iso = now.strftime("%Y-%m-%dT23:59:59Z")

    return start_iso, end_iso


def is_within_range(
    timestamp: str | None,
    start_iso: str | None,
    end_iso: str | None,
) -> bool:
    if not start_iso and not end_iso:
        return True
    dt = parse_iso_datetime(timestamp)
    if dt is None:
        return False
    start_dt = parse_iso_datetime(start_iso) if start_iso else None
    end_dt = parse_iso_datetime(end_iso) if end_iso else None
    if start_dt and dt < start_dt:
        return False
    return not (end_dt and dt > end_dt)
