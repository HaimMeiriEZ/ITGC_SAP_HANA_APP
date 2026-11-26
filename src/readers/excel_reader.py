import re
from io import BytesIO
from itertools import islice
from pathlib import Path
from typing import Any, Iterator

from openpyxl import load_workbook

from src.readers.date_normalize import normalize_row_dates
from src.readers.format_detect import detect_tabular_format, format_mismatch_message
from src.readers.header_utils import build_row_dict, uniquify_headers

_OPENPYXL_SUFFIXES = {".xlsx", ".xlsm", ".xltx", ".xltm"}


class ExcelFileReader:
    def read(self, file_path: Path) -> list[dict[str, Any]]:
        return [row for batch in self.read_in_batches(file_path) for row in batch]

    def read_in_batches(self, file_path: Path, chunk_size: int = 20000) -> Iterator[list[dict[str, Any]]]:
        """Read spreadsheet-like files; route by content sniff when needed.

        For ``text`` / ``html_mime`` content (even with a ``.xls`` suffix),
        delegates to the dedicated readers so callers that still use
        ``ExcelFileReader`` directly keep working.
        """
        detected = detect_tabular_format(file_path)

        if detected == "text":
            from src.readers.text_reader import TextFileReader

            yield from TextFileReader().read_in_batches(file_path, chunk_size=chunk_size)
            return

        if detected == "html_mime":
            from src.readers.html_table_reader import HtmlTableReader

            yield from HtmlTableReader().read_in_batches(file_path, chunk_size=chunk_size)
            return

        if detected == "xlsx":
            yield from self.read_xlsx_batches(file_path, chunk_size)
            return

        if detected == "xls":
            yield from self.read_xls_batches(file_path, chunk_size)
            return

        raise ValueError(format_mismatch_message(file_path, detected))

    def read_xlsx_batches(self, file_path: Path, chunk_size: int = 20000) -> Iterator[list[dict[str, Any]]]:
        # openpyxl validates by suffix; OOXML content saved as .xls must be opened via buffer.
        if file_path.suffix.lower() in _OPENPYXL_SUFFIXES:
            workbook = load_workbook(file_path, data_only=True, read_only=True)
        else:
            workbook = load_workbook(BytesIO(file_path.read_bytes()), data_only=True, read_only=True)
        try:
            best_sheet = None
            best_header_index = 0
            best_score = -1

            for sheet in workbook.worksheets:
                preview_rows = list(islice(sheet.iter_rows(values_only=True), 50))
                if not preview_rows:
                    continue

                header_index, score = self._find_header_row_index(preview_rows)
                if score > best_score:
                    best_sheet = sheet
                    best_header_index = header_index
                    best_score = score

            if best_sheet is None:
                return

            rows_iter = best_sheet.iter_rows(values_only=True)
            headers: list[str] | None = None
            header_positions: list[int] = []
            current_batch: list[dict[str, Any]] = []

            for row_index, row in enumerate(rows_iter):
                if row_index < best_header_index:
                    continue
                if row_index == best_header_index:
                    header_positions = [index for index, value in enumerate(row) if value not in (None, "")]
                    raw_headers = [str(row[index]).strip() for index in header_positions]
                    headers = uniquify_headers(raw_headers)
                    continue

                if headers is None:
                    continue
                if not any(value not in (None, "") for value in row):
                    continue

                item = build_row_dict(headers, row, header_positions)
                # openpyxl returns datetime objects — normalize to ISO strings.
                # Datetime cells → ISO; slash strings rare in xlsx — keep MDY consistent with SAP text.
                current_batch.append(normalize_row_dates(item, slash_order="mdy"))
                if len(current_batch) >= chunk_size:
                    yield current_batch
                    current_batch = []

            if current_batch:
                yield current_batch
        finally:
            workbook.close()

    def read_xls_batches(self, file_path: Path, chunk_size: int = 20000) -> Iterator[list[dict[str, Any]]]:
        try:
            import xlrd
        except ImportError as exc:  # pragma: no cover - dependency should be installed
            raise RuntimeError(
                "קריאת קבצי .xls דורשת את הספרייה xlrd. התקינו: pip install 'xlrd>=2.0.1'"
            ) from exc

        workbook = xlrd.open_workbook(str(file_path), on_demand=True)
        try:
            best_sheet = None
            best_header_index = 0
            best_score = -1

            for sheet_index in range(workbook.nsheets):
                sheet = workbook.sheet_by_index(sheet_index)
                preview_limit = min(50, sheet.nrows)
                preview_rows = [
                    tuple(sheet.row_values(row_index))
                    for row_index in range(preview_limit)
                ]
                if not preview_rows:
                    continue

                header_index, score = self._find_header_row_index(preview_rows)
                if score > best_score:
                    best_sheet = sheet
                    best_header_index = header_index
                    best_score = score

            if best_sheet is None:
                return

            headers: list[str] | None = None
            header_positions: list[int] = []
            current_batch: list[dict[str, Any]] = []

            for row_index in range(best_sheet.nrows):
                row = tuple(best_sheet.row_values(row_index))
                if row_index < best_header_index:
                    continue
                if row_index == best_header_index:
                    header_positions = [
                        index
                        for index, value in enumerate(row)
                        if value not in (None, "")
                    ]
                    raw_headers = [str(row[index]).strip() for index in header_positions]
                    headers = uniquify_headers(raw_headers)
                    continue

                if headers is None:
                    continue
                if not any(value not in (None, "") for value in row):
                    continue

                item = build_row_dict(headers, row, header_positions)
                current_batch.append(normalize_row_dates(item, slash_order="mdy"))
                if len(current_batch) >= chunk_size:
                    yield current_batch
                    current_batch = []

            if current_batch:
                yield current_batch
        finally:
            workbook.release_resources()

    @staticmethod
    def _find_header_row_index(rows: list[tuple[Any, ...]]) -> tuple[int, int]:
        best_index = 0
        best_score = -1

        for index, row in enumerate(rows[:50]):
            cells = [str(value).strip() for value in row if value not in (None, "")]
            if len(cells) < 2:
                continue

            identifier_like = [
                cell
                for cell in cells
                if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_/@ .\-:%]*", cell)
            ]
            score = len(identifier_like)
            if score >= 2 and score > best_score:
                best_index = index
                best_score = score

        return best_index, best_score
