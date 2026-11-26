"""Read SAP/browser Excel-like HTML or MIME multipart exports as row dicts."""

from __future__ import annotations

import email
import re
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Iterator

from src.readers.date_normalize import normalize_row_dates
from src.readers.header_utils import uniquify_headers


class _TableHTMLParser(HTMLParser):
    """Collect the first HTML table into a list of rows (list of cell strings)."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.in_table = False
        self.in_row = False
        self.in_cell = False
        self.tables: list[list[list[str]]] = []
        self._current_table: list[list[str]] = []
        self._current_row: list[str] = []
        self._cell_parts: list[str] = []
        self._table_depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        name = tag.lower()
        if name == "table":
            self._table_depth += 1
            if self._table_depth == 1:
                self.in_table = True
                self._current_table = []
            return
        if not self.in_table or self._table_depth != 1:
            return
        if name == "tr":
            self.in_row = True
            self._current_row = []
        elif name in {"td", "th"} and self.in_row:
            self.in_cell = True
            self._cell_parts = []

    def handle_endtag(self, tag: str) -> None:
        name = tag.lower()
        if name == "table":
            if self._table_depth == 1 and self.in_table:
                if self._current_table:
                    self.tables.append(self._current_table)
                self.in_table = False
                self._current_table = []
            self._table_depth = max(0, self._table_depth - 1)
            return
        if not self.in_table:
            return
        if name in {"td", "th"} and self.in_cell:
            text = re.sub(r"\s+", " ", "".join(self._cell_parts)).strip()
            self._current_row.append(text)
            self.in_cell = False
            self._cell_parts = []
        elif name == "tr" and self.in_row:
            if any(cell.strip() for cell in self._current_row):
                self._current_table.append(self._current_row)
            self.in_row = False
            self._current_row = []

    def handle_data(self, data: str) -> None:
        if self.in_cell:
            self._cell_parts.append(data)


class HtmlTableReader:
    """Parse HTML / MIME-HTML spreadsheet exports into dict rows."""

    def read(self, file_path: Path) -> list[dict[str, Any]]:
        return [row for batch in self.read_in_batches(file_path) for row in batch]

    def read_in_batches(
        self, file_path: Path, chunk_size: int = 20000
    ) -> Iterator[list[dict[str, Any]]]:
        html_text = self._load_html_text(file_path)
        if not html_text.strip():
            raise ValueError(
                f"הקובץ '{file_path.name}' הוא ייצוא HTML/MIME ריק או לא קריא. "
                "יש לשמור מ-Excel כ-Workbook ‏(*.xlsx)."
            )

        parser = _TableHTMLParser()
        parser.feed(html_text)
        parser.close()

        if not parser.tables:
            raise ValueError(
                f"הקובץ '{file_path.name}' הוא ייצוא HTML/MIME ולא Excel בינארי, "
                "ולא נמצאה טבלה לקריאה. יש לפתוח ב-Excel ולשמור כ-Workbook ‏(*.xlsx)."
            )

        # Prefer the widest non-trivial table (SAP exports often wrap one data table).
        table = max(parser.tables, key=lambda rows: (len(rows), max((len(r) for r in rows), default=0)))
        if len(table) < 2:
            raise ValueError(
                f"הקובץ '{file_path.name}' מכיל טבלת HTML ללא שורות נתונים. "
                "יש לשמור מ-Excel כ-Workbook ‏(*.xlsx)."
            )

        header_index = self._find_header_row_index(table)
        raw_headers = [cell.strip() for cell in table[header_index]]
        headers = uniquify_headers(raw_headers)
        if sum(1 for header in headers if header) < 2:
            raise ValueError(
                f"הקובץ '{file_path.name}' מכיל טבלת HTML ללא כותרות מספיקות. "
                "יש לשמור מ-Excel כ-Workbook ‏(*.xlsx)."
            )

        current_batch: list[dict[str, Any]] = []
        for row_cells in table[header_index + 1 :]:
            item: dict[str, Any] = {}
            for index, header in enumerate(headers):
                if not header:
                    continue
                item[header] = row_cells[index] if index < len(row_cells) else ""
            if not any(str(value).strip() for value in item.values()):
                continue
            # MIME/HTML SAP exports typically use US MM/DD/YYYY dates.
            current_batch.append(normalize_row_dates(item, slash_order="mdy"))
            if len(current_batch) >= chunk_size:
                yield current_batch
                current_batch = []

        if current_batch:
            yield current_batch

    @staticmethod
    def _find_header_row_index(table: list[list[str]]) -> int:
        best_index = 0
        best_score = -1
        for index, row in enumerate(table[:40]):
            cells = [cell.strip() for cell in row if cell and cell.strip()]
            if len(cells) < 2:
                continue
            identifier_like = sum(
                1
                for cell in cells
                if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_/@ .\-:%]*", cell)
            )
            if identifier_like >= 2 and identifier_like > best_score:
                best_index = index
                best_score = identifier_like
        return best_index

    @classmethod
    def _load_html_text(cls, file_path: Path) -> str:
        raw = file_path.read_bytes()
        if not raw:
            return ""

        # Prefer UTF-8 / UTF-16 / cp1255 for SAP/Windows exports.
        text = cls._decode_bytes(raw)
        stripped = text.lstrip()
        if stripped.lower().startswith("mime-version") or "content-type: multipart" in stripped[:500].lower():
            return cls._extract_html_from_mime(text)
        return text

    @staticmethod
    def _decode_bytes(raw: bytes) -> str:
        if raw.startswith(b"\xff\xfe"):
            return raw.decode("utf-16-le", errors="replace")
        if raw.startswith(b"\xfe\xff"):
            return raw.decode("utf-16-be", errors="replace")
        if raw.startswith(b"\xef\xbb\xbf"):
            return raw.decode("utf-8-sig", errors="replace")
        for encoding in ("utf-8", "cp1255", "cp1252", "latin-1"):
            try:
                return raw.decode(encoding)
            except UnicodeDecodeError:
                continue
        return raw.decode("latin-1", errors="replace")

    @staticmethod
    def _extract_html_from_mime(mime_text: str) -> str:
        message = email.message_from_string(mime_text)
        html_parts: list[str] = []
        if message.is_multipart():
            for part in message.walk():
                content_type = (part.get_content_type() or "").lower()
                if content_type not in {"text/html", "application/vnd.ms-excel"}:
                    # SAP often labels HTML excel as application/vnd.ms-excel.
                    payload = part.get_payload(decode=True)
                    if payload and b"<html" in payload[:2000].lower():
                        charset = part.get_content_charset() or "utf-8"
                        try:
                            html_parts.append(payload.decode(charset, errors="replace"))
                        except LookupError:
                            html_parts.append(payload.decode("utf-8", errors="replace"))
                    continue
                payload = part.get_payload(decode=True)
                if not payload:
                    continue
                charset = part.get_content_charset() or "utf-8"
                try:
                    html_parts.append(payload.decode(charset, errors="replace"))
                except LookupError:
                    html_parts.append(payload.decode("utf-8", errors="replace"))
        else:
            payload = message.get_payload(decode=True)
            if isinstance(payload, bytes):
                charset = message.get_content_charset() or "utf-8"
                try:
                    return payload.decode(charset, errors="replace")
                except LookupError:
                    return payload.decode("utf-8", errors="replace")
            if isinstance(payload, str):
                return payload

        if html_parts:
            return "\n".join(html_parts)

        # Fallback: strip MIME headers and keep body starting at <html.
        lower = mime_text.lower()
        idx = lower.find("<html")
        if idx >= 0:
            return mime_text[idx:]
        return mime_text
