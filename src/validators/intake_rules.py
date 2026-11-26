from __future__ import annotations

import re
from collections import Counter
from typing import Iterable

from src.models.validation_result import ValidationIssue


# Intake issues are structural/file-level or mandatory-value violations discovered
# during ingestion. Centralizing this rule avoids drift between pipeline/reporting.
def is_intake_issue(issue: ValidationIssue) -> bool:
    msg = str(issue.message or "")
    if issue.row_number == 0:
        return (
            "עמודת חובה חסרה" in msg
            or "אינו תואם למבנה" in msg
            or "נדרשת לפחות" in msg
        )
    return issue.row_number > 0 and "ערך חובה חסר" in msg


def has_intake_issues(issues: Iterable[ValidationIssue]) -> bool:
    return any(is_intake_issue(issue) for issue in issues)


_SOURCE_HEADER_RE = re.compile(r"עמודה במקור:\s*(.+?)\s*\)\s*$")


def _field_label(issue: ValidationIssue) -> str:
    """Build a compact field label: TECH or TECH/SourceHeader."""
    tech = str(issue.column_name or "").strip()
    message = str(issue.message or "")
    source_match = _SOURCE_HEADER_RE.search(message)
    source_header = source_match.group(1).strip() if source_match else ""
    if tech and source_header and source_header.upper() != tech.upper():
        return f"{tech}/{source_header}"
    if tech:
        return tech
    if source_header:
        return source_header
    return message.strip() or "לא ידוע"


def summarize_intake_issues(issues: Iterable[ValidationIssue], max_length: int = 120) -> str:
    """Group intake issues by field with counts for log/report previews."""
    issue_list = [issue for issue in issues if is_intake_issue(issue)]
    if not issue_list:
        return "ללא שגיאות"

    missing_value_counts: Counter[str] = Counter()
    missing_column_counts: Counter[str] = Counter()
    other_messages: list[str] = []

    for issue in issue_list:
        msg = str(issue.message or "")
        if issue.row_number > 0 and "ערך חובה חסר" in msg:
            missing_value_counts[_field_label(issue)] += 1
            continue
        if issue.row_number == 0 and "עמודת חובה חסרה" in msg:
            missing_column_counts[_field_label(issue)] += 1
            continue
        text = msg.strip()
        if text and text not in other_messages:
            other_messages.append(text)

    parts: list[str] = []
    if missing_value_counts:
        details = ", ".join(
            f"{field} ({count})" for field, count in missing_value_counts.most_common()
        )
        parts.append(f"ערך חובה חסר בשדות: {details}")
    if missing_column_counts:
        details = ", ".join(
            f"{field} ({count})" for field, count in missing_column_counts.most_common()
        )
        parts.append(f"עמודת חובה חסרה: {details}")
    parts.extend(other_messages)

    if not parts:
        return "ללא שגיאות"

    preview = " | ".join(parts)
    if len(preview) <= max_length:
        return preview
    return f"{preview[: max_length - 3]}..."


def intake_failure_reasons(issues: Iterable[ValidationIssue]) -> str:
    summary = summarize_intake_issues(issues, max_length=300)
    return "-" if summary == "ללא שגיאות" else summary
