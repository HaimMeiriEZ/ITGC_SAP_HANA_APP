"""Shared helpers for normalizing export header rows."""

from __future__ import annotations

from typing import Iterable, Sequence


def uniquify_headers(headers: Sequence[str | None]) -> list[str]:
    """Return header labels with duplicate names disambiguated.

    The first occurrence of a name is kept as-is. Later duplicates become
    ``Name__2``, ``Name__3``, … so dict-based row parsing does not collapse
    SE16 columns that share a descriptive title (e.g. two
    ``Authorization value`` columns for LOW/HIGH).
    """
    seen: dict[str, int] = {}
    result: list[str] = []
    for raw in headers:
        name = str(raw or "").strip()
        if not name:
            result.append("")
            continue
        count = seen.get(name, 0) + 1
        seen[name] = count
        if count == 1:
            result.append(name)
        else:
            result.append(f"{name}__{count}")
    return result


def build_row_dict(
    headers: Sequence[str],
    values: Sequence[object],
    positions: Iterable[int] | None = None,
) -> dict[str, object]:
    """Map header labels to cell values, skipping blank header slots."""
    item: dict[str, object] = {}
    if positions is None:
        for position, header in enumerate(headers):
            if not header:
                continue
            item[header] = values[position] if position < len(values) else None
        return item

    for position, index in enumerate(positions):
        if position >= len(headers):
            break
        header = headers[position]
        if not header:
            continue
        item[header] = values[index] if index < len(values) else None
    return item
