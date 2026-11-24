"""Unified tabular intake: choose reader by content sniff, not file suffix."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Iterator

from src.readers.excel_reader import ExcelFileReader
from src.readers.format_detect import detect_tabular_format, format_mismatch_message
from src.readers.html_table_reader import HtmlTableReader
from src.readers.text_reader import TextFileReader


def read_tabular_rows(path: Path) -> list[dict[str, Any]]:
    return [row for batch in iter_tabular_batches(path) for row in batch]


def iter_tabular_batches(
    path: Path, chunk_size: int = 20000
) -> Iterator[list[dict[str, Any]]]:
    """Yield row batches using the reader that matches file content."""
    detected = detect_tabular_format(path)

    if detected == "text":
        yield from TextFileReader().read_in_batches(path, chunk_size=chunk_size)
        return

    if detected == "html_mime":
        yield from HtmlTableReader().read_in_batches(path, chunk_size=chunk_size)
        return

    if detected == "xlsx":
        yield from ExcelFileReader().read_xlsx_batches(path, chunk_size=chunk_size)
        return

    if detected == "xls":
        yield from ExcelFileReader().read_xls_batches(path, chunk_size=chunk_size)
        return

    raise ValueError(format_mismatch_message(path, detected))
