"""Normalize date-like cell values to ISO ``YYYY-MM-DD`` strings."""

from __future__ import annotations

import re
from datetime import date, datetime
from typing import Any, Literal, Mapping, MutableMapping

from src.services.user_preview_service import parse_user_preview_date

SlashOrder = Literal["mdy", "dmy", "auto"]

_SLASH_OR_DOT_DATE = re.compile(
    r"^\d{1,2}[./]\d{1,2}[./]\d{2,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$"
)
_ISO_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}")
_COMPACT_DATE = re.compile(r"^\d{8}$")


def looks_like_date_value(value: object) -> bool:
    if isinstance(value, (datetime, date)):
        return True
    text = str(value or "").strip()
    if not text:
        return False
    if _ISO_DATE.match(text) or _COMPACT_DATE.match(text) or _SLASH_OR_DOT_DATE.match(text):
        return True
    return False


def to_iso_date_string(value: object, *, slash_order: SlashOrder = "mdy") -> str | None:
    parsed = parse_user_preview_date(value, prefer=slash_order)
    if parsed is None:
        return None
    return parsed.strftime("%Y-%m-%d")


def normalize_row_dates(
    row: Mapping[str, Any] | MutableMapping[str, Any],
    *,
    slash_order: SlashOrder = "mdy",
) -> dict[str, Any]:
    """Return a copy of *row* with date-like values normalized to ISO strings."""
    normalized: dict[str, Any] = {}
    for key, value in row.items():
        if str(key).startswith("__"):
            normalized[key] = value
            continue
        if not looks_like_date_value(value):
            normalized[key] = value
            continue
        iso_value = to_iso_date_string(value, slash_order=slash_order)
        normalized[key] = iso_value if iso_value is not None else value
    return normalized


def normalize_batch_dates(
    rows: list[dict[str, Any]],
    *,
    slash_order: SlashOrder = "mdy",
) -> list[dict[str, Any]]:
    return [normalize_row_dates(row, slash_order=slash_order) for row in rows]
