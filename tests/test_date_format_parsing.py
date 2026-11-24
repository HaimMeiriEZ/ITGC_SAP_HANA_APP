"""Date parsing: MDY from text/HTML .xls vs datetime from XLSX."""

from __future__ import annotations

import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook

from src.readers.date_normalize import normalize_row_dates
from src.readers.html_table_reader import HtmlTableReader
from src.readers.tabular import read_tabular_rows
from src.readers.text_reader import TextFileReader
from src.services.user_preview_service import parse_user_preview_date


class ParseUserPreviewDateTests(unittest.TestCase):
    def test_mdy_ambiguous_prefers_us_order(self) -> None:
        parsed = parse_user_preview_date("8/1/2024", prefer="mdy")
        self.assertIsNotNone(parsed)
        assert parsed is not None
        self.assertEqual(parsed.date(), date(2024, 8, 1))

    def test_mdy_november_25(self) -> None:
        parsed = parse_user_preview_date("11/25/2021", prefer="mdy")
        self.assertIsNotNone(parsed)
        assert parsed is not None
        self.assertEqual(parsed.date(), date(2021, 11, 25))

    def test_unambiguous_dmy(self) -> None:
        parsed = parse_user_preview_date("25/11/2021", prefer="mdy")
        self.assertIsNotNone(parsed)
        assert parsed is not None
        self.assertEqual(parsed.date(), date(2021, 11, 25))

    def test_datetime_object(self) -> None:
        parsed = parse_user_preview_date(datetime(2021, 6, 10, 0, 0))
        self.assertIsNotNone(parsed)
        assert parsed is not None
        self.assertEqual(parsed.date(), date(2021, 6, 10))

    def test_iso_with_time_string(self) -> None:
        parsed = parse_user_preview_date("2021-06-10 00:00:00")
        self.assertIsNotNone(parsed)
        assert parsed is not None
        self.assertEqual(parsed.date(), date(2021, 6, 10))


class NormalizeOnReadTests(unittest.TestCase):
    def test_normalize_row_dates_mdy_to_iso(self) -> None:
        row = normalize_row_dates(
            {"Start date": "11/25/2021", "Role": "Z_ROLE"},
            slash_order="mdy",
        )
        self.assertEqual(row["Start date"], "2021-11-25")
        self.assertEqual(row["Role"], "Z_ROLE")

    def test_text_reader_normalizes_slash_dates(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "agr_users.xls"
            content = "Client\tRole\tStart date\tEnd date\n100\tZ_ROLE\t8/1/2024\t12/31/9999\n"
            path.write_bytes(b"\xff\xfe" + content.encode("utf-16-le"))
            rows = TextFileReader().read(path)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].get("Start date"), "2024-08-01")
            self.assertEqual(rows[0].get("End date"), "9999-12-31")

    def test_html_reader_normalizes_slash_dates(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "agr_users.xls"
            path.write_text(
                "<html><body><table>"
                "<tr><td>Client</td><td>Role</td><td>Start date</td></tr>"
                "<tr><td>110</td><td>Z_ADMIN</td><td>11/25/2021</td></tr>"
                "</table></body></html>",
                encoding="utf-8",
            )
            rows = HtmlTableReader().read(path)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].get("Start date"), "2021-11-25")

    def test_xlsx_datetime_normalized_to_iso(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "usr02.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Cl.", "User Name", "Last Logon Date"])
            sheet.append(["100", "ALONR", datetime(2026, 10, 26)])
            workbook.save(path)
            rows = read_tabular_rows(path)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].get("Last Logon Date"), "2026-10-26")
            parsed = parse_user_preview_date(rows[0].get("Last Logon Date"))
            self.assertIsNotNone(parsed)
            assert parsed is not None
            self.assertEqual(parsed.date(), date(2026, 10, 26))


if __name__ == "__main__":
    unittest.main()
