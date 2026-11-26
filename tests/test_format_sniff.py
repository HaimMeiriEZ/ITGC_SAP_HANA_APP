"""Content-based format sniffing and reader routing tests."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from src.pipeline import _read_rows
from src.readers.format_detect import detect_tabular_format
from src.readers.html_table_reader import HtmlTableReader
from src.readers.tabular import read_tabular_rows
from src.readers.text_reader import TextFileReader


FIXTURES = Path(__file__).resolve().parent / "fixtures"


class FormatDetectTests(unittest.TestCase):
    def test_utf16_xls_detected_as_text(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "agr_like.xls"
            content = "Client\tRole\tUser Name\n100\tZ_ROLE\tDEMO\n"
            path.write_bytes(b"\xff\xfe" + content.encode("utf-16-le"))
            self.assertEqual(detect_tabular_format(path), "text")

    def test_zip_with_xls_suffix_detected_as_xlsx(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "sheet.xls"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Client", "Role", "User Name"])
            sheet.append(["100", "Z_ROLE", "DEMO"])
            # Save as real xlsx bytes, then rename extension to .xls
            xlsx_path = Path(temp_dir) / "sheet.xlsx"
            workbook.save(xlsx_path)
            path.write_bytes(xlsx_path.read_bytes())
            self.assertEqual(detect_tabular_format(path), "xlsx")

    def test_mime_html_detected(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "usr02.xls"
            path.write_text(
                "MIME-Version: 1.0\n"
                "Content-Type: text/html; charset=utf-8\n\n"
                "<html><body><table>"
                "<tr><td>Cl.</td><td>User Name</td><td>User Lock Status</td></tr>"
                "<tr><td>100</td><td>DEMOUSER</td><td>0</td></tr>"
                "</table></body></html>\n",
                encoding="utf-8",
            )
            self.assertEqual(detect_tabular_format(path), "html_mime")


class XlsAsTextRoutingTests(unittest.TestCase):
    def test_xls_utf16_read_via_text_reader_path(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "agr_1251_fake.xls"
            content = (
                "Client\tRole\tObject\tField name\tAuthorization value\tAuthorization value\n"
                "100\tZ_ROLE\tS_TCODE\tTCD\tSU01\tSU10\n"
            )
            path.write_bytes(b"\xff\xfe" + content.encode("utf-16-le"))

            rows = read_tabular_rows(path)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].get("Client"), "100")
            self.assertEqual(rows[0].get("Role"), "Z_ROLE")
            self.assertEqual(rows[0].get("Authorization value"), "SU01")
            self.assertEqual(rows[0].get("Authorization value__2"), "SU10")

            # Direct TextFileReader must also accept the same bytes.
            text_rows = TextFileReader().read(path)
            self.assertEqual(len(text_rows), 1)

    def test_pipeline_read_rows_xls_as_text(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "ust04_like.xls"
            content = "Cl.\tUser Name\tProfile\n100\tALONR\tSAP_ALL\n"
            path.write_bytes(b"\xff\xfe" + content.encode("utf-16-le"))
            rows = _read_rows(path, source_hint="UST04")
            self.assertEqual(len(rows), 1)
            self.assertEqual(str(rows[0].get("User Name", "")).strip(), "ALONR")

    def test_xls_that_is_xlsx_reads_with_openpyxl_path(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            xlsx_path = Path(temp_dir) / "tmp.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Cl.", "User Name", "Profile"])
            sheet.append(["100", "BATCH", "SAP_ALL"])
            workbook.save(xlsx_path)

            path = Path(temp_dir) / "ust04_100.xls"
            path.write_bytes(xlsx_path.read_bytes())
            rows = read_tabular_rows(path)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].get("User Name"), "BATCH")


class HtmlMimeReaderTests(unittest.TestCase):
    def test_simple_html_table(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "users.xls"
            path.write_text(
                "<html><body><table>"
                "<tr><th>Cl.</th><th>User Name</th><th>User Lock Status</th></tr>"
                "<tr><td>100</td><td>DEMOUSER</td><td>0</td></tr>"
                "</table></body></html>",
                encoding="utf-8",
            )
            rows = HtmlTableReader().read(path)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].get("User Name"), "DEMOUSER")

    def test_mime_wrapped_html_via_tabular(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "usr02_mime.xls"
            path.write_text(
                "MIME-Version: 1.0\n"
                'Content-Type: multipart/related; boundary="BOUNDARY"\n\n'
                "--BOUNDARY\n"
                "Content-Type: text/html; charset=utf-8\n\n"
                "<html><body><table>"
                "<tr><td>Cl.</td><td>User Name</td><td>Profile</td></tr>"
                "<tr><td>100</td><td>ALONR</td><td>SAP_ALL</td></tr>"
                "</table></body></html>\n"
                "--BOUNDARY--\n",
                encoding="utf-8",
            )
            self.assertEqual(detect_tabular_format(path), "html_mime")
            rows = read_tabular_rows(path)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].get("User Name"), "ALONR")


class ExistingXlsFixtureRegressionTests(unittest.TestCase):
    def test_existing_binary_xls_fixture_still_readable(self) -> None:
        path = FIXTURES / "usr02_descriptive.xls"
        if not path.exists():
            self.skipTest("binary xls fixture missing")
        self.assertEqual(detect_tabular_format(path), "xls")
        rows = read_tabular_rows(path)
        self.assertGreaterEqual(len(rows), 1)


if __name__ == "__main__":
    unittest.main()
