"""Detect real tabular file format from content magic bytes (not extension)."""

from __future__ import annotations

from pathlib import Path
from typing import Literal

TabularFormat = Literal["xlsx", "xls", "text", "html_mime", "unknown"]

_OLE_MAGIC = b"\xd0\xcf\x11\xe0"
_ZIP_MAGIC = b"PK\x03\x04"
_UTF16_LE_BOM = b"\xff\xfe"
_UTF16_BE_BOM = b"\xfe\xff"
_UTF8_BOM = b"\xef\xbb\xbf"


def detect_tabular_format(path: Path, sample_size: int = 512) -> TabularFormat:
    """Return the content-based format of a tabular export file."""
    try:
        with path.open("rb") as handle:
            sample = handle.read(sample_size)
    except OSError:
        return "unknown"

    if not sample:
        return "unknown"

    if sample.startswith(_ZIP_MAGIC):
        return "xlsx"

    if sample.startswith(_OLE_MAGIC):
        return "xls"

    if sample.startswith((_UTF16_LE_BOM, _UTF16_BE_BOM)):
        return "text"

    if sample.startswith(_UTF8_BOM):
        text_head = sample[3:]
    else:
        text_head = sample

    # ASCII / UTF-8 textual probes (HTML/MIME or delimited text).
    try:
        ascii_head = text_head.decode("ascii", errors="ignore")
    except Exception:
        ascii_head = ""

    lowered = ascii_head.lstrip().lower()
    if (
        lowered.startswith("mime-version")
        or lowered.startswith("<html")
        or lowered.startswith("<!doctype html")
        or "content-type: multipart" in lowered
        or "content-type: text/html" in lowered
        or "<table" in lowered[:400].lower()
    ):
        return "html_mime"

    # Delimited text without BOM (tabs / common separators in first line).
    try:
        decoded = text_head.decode("utf-8", errors="ignore")
    except Exception:
        decoded = ascii_head
    first_line = decoded.splitlines()[0] if decoded else ""
    if first_line.count("\t") >= 1 or first_line.count(";") >= 2 or first_line.count(",") >= 2:
        # Prefer text when it looks like a header/data row, not binary garbage.
        printable_ratio = sum(1 for ch in first_line if ch.isprintable() or ch in "\t") / max(
            len(first_line), 1
        )
        if printable_ratio > 0.85:
            return "text"

    # Extension fallback for known spreadsheet types that sniff failed.
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        return "xlsx"
    if suffix == ".xls":
        return "xls"
    if suffix in {".txt", ".csv"}:
        return "text"

    return "unknown"


def format_mismatch_message(path: Path, detected: TabularFormat) -> str:
    """Hebrew explanation when content does not match a naive extension assumption."""
    suffix = path.suffix.lower() or "(ללא סיומת)"
    if detected == "html_mime":
        return (
            f"הקובץ '{path.name}' (סיומת {suffix}) הוא ייצוא HTML/MIME ולא Excel בינארי. "
            "יש לפתוח ב-Excel ולשמור כ-Workbook ‏(*.xlsx), או להשאיר את הכלי לנסות לפענח HTML."
        )
    if detected == "text":
        return (
            f"הקובץ '{path.name}' (סיומת {suffix}) זוהה כקובץ טקסט (למשל UTF-16/CSV) ולא כ-Excel בינארי; "
            "הקובץ ייקרא כטקסט."
        )
    if detected == "xlsx" and suffix == ".xls":
        return (
            f"הקובץ '{path.name}' עם סיומת .xls מכיל בפועל פורמט xlsx; "
            "הקובץ ייקרא כ-xlsx."
        )
    if detected == "unknown":
        return (
            f"לא ניתן לזהות את פורמט הקובץ '{path.name}'. "
            "שמרו מ-Excel כ-Workbook ‏(*.xlsx) או כייצוא טקסט מופרד בטאבים."
        )
    return f"זוהה פורמט {detected} עבור '{path.name}'."
