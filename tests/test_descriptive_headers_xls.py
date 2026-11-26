"""Tests for descriptive SE16 headers, duplicate columns, and .xls intake."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from src.pipeline import _read_rows
from src.readers.excel_reader import ExcelFileReader
from src.readers.header_utils import uniquify_headers
from src.readers.text_reader import TextFileReader
from src.validators.engine import ValidationEngine
from src.validators.spec_rules import matches_column_alias, normalize_name

FIXTURES = Path(__file__).resolve().parent / "fixtures"


class UniquifyHeadersTests(unittest.TestCase):
    def test_duplicate_headers_get_numeric_suffix(self) -> None:
        headers = uniquify_headers(
            ["Role", "Authorization value", "Authorization value", "Object"]
        )
        self.assertEqual(
            headers,
            ["Role", "Authorization value", "Authorization value__2", "Object"],
        )

    def test_unique_headers_unchanged(self) -> None:
        headers = uniquify_headers(["BNAME", "UFLAG", "TRDAT"])
        self.assertEqual(headers, ["BNAME", "UFLAG", "TRDAT"])


class DescriptiveAliasTests(unittest.TestCase):
    def test_usr02_descriptive_aliases_match(self) -> None:
        columns = {
            normalize_name(name)
            for name in (
                "Cl.",
                "User Name",
                "User Lock Status",
                "Last Logon Date",
                "Last Logon Time",
                "User Type",
                "Creation Date of User Master",
                "Date of Last Password Change",
                "Indicator: Password Is Initial",
            )
        }
        for field in (
            "MANDT",
            "BNAME",
            "UFLAG",
            "TRDAT",
            "LTIME",
            "USTYP",
            "ERDAT",
            "PWDCHGDATE",
            "PWDINITIAL",
        ):
            self.assertTrue(
                matches_column_alias(columns, field),
                msg=f"expected alias match for {field}",
            )

    def test_agr1251_authorization_value_aliases(self) -> None:
        columns = {
            normalize_name(name)
            for name in (
                "Client",
                "Role",
                "Object",
                "Field name",
                "Authorization value",
                "Authorization value__2",
            )
        }
        for field in ("MANDT", "AGR_NAME", "OBJECT", "FIELD", "LOW", "HIGH"):
            self.assertTrue(
                matches_column_alias(columns, field),
                msg=f"expected alias match for {field}",
            )

    def test_e070_request_task_alias(self) -> None:
        columns = {normalize_name("Request/Task"), normalize_name("Owner"), normalize_name("Date")}
        self.assertTrue(matches_column_alias(columns, "TRKORR"))
        self.assertTrue(matches_column_alias(columns, "AS4USER"))
        self.assertTrue(matches_column_alias(columns, "AS4DATE"))

    def test_validation_engine_accepts_descriptive_usr02(self) -> None:
        rows = [
            {
                "Cl.": "100",
                "User Name": "DEMOUSER",
                "User Lock Status": "0",
                "Last Logon Date": "2026-01-15",
                "Last Logon Time": "10:00:00",
                "User Type": "A",
                "__source_file": "usr02_descriptive.xlsx",
            }
        ]
        result = ValidationEngine().validate(rows, source_name="USR02")
        self.assertEqual(result.detected_profile, "USR02")
        structure_issues = [
            issue
            for issue in result.issues
            if "אינו תואם למבנה המצופה" in issue.message or "חסר" in issue.message
        ]
        self.assertEqual(structure_issues, [])


class DuplicateHeaderReaderTests(unittest.TestCase):
    def test_xlsx_keeps_both_authorization_values(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "agr_1251_dup.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(
                [
                    "Client",
                    "Role",
                    "Object",
                    "Field name",
                    "Authorization value",
                    "Authorization value",
                ]
            )
            sheet.append(["100", "Z_ROLE", "S_TCODE", "TCD", "SU01", "SU10"])
            workbook.save(path)

            rows = ExcelFileReader().read(path)
            self.assertEqual(len(rows), 1)
            row = rows[0]
            self.assertEqual(row.get("Authorization value"), "SU01")
            self.assertEqual(row.get("Authorization value__2"), "SU10")

            columns = {normalize_name(key) for key in row}
            self.assertTrue(matches_column_alias(columns, "LOW"))
            self.assertTrue(matches_column_alias(columns, "HIGH"))

    def test_txt_keeps_both_authorization_values(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "agr_1251_dup.txt"
            path.write_text(
                "Client\tRole\tObject\tField name\tAuthorization value\tAuthorization value\n"
                "100\tZ_ROLE\tS_TCODE\tTCD\tSU01\tSU10\n",
                encoding="utf-8",
            )
            rows = TextFileReader().read(path)
            self.assertEqual(len(rows), 1)
            row = rows[0]
            self.assertEqual(row.get("Authorization value"), "SU01")
            self.assertEqual(row.get("Authorization value__2"), "SU10")


class XlsReaderTests(unittest.TestCase):
    def test_read_descriptive_usr02_xls(self) -> None:
        path = FIXTURES / "usr02_descriptive.xls"
        self.assertTrue(path.exists(), msg=f"missing fixture: {path}")
        rows = ExcelFileReader().read(path)
        self.assertGreaterEqual(len(rows), 1)
        row = rows[0]
        columns = {normalize_name(key) for key in row}
        self.assertTrue(matches_column_alias(columns, "BNAME"))
        self.assertTrue(matches_column_alias(columns, "UFLAG"))
        self.assertTrue(matches_column_alias(columns, "TRDAT"))
        self.assertTrue(matches_column_alias(columns, "MANDT"))

        result = ValidationEngine().validate(
            [{**row, "__source_file": path.name} for row in rows],
            source_name="USR02",
        )
        self.assertEqual(result.detected_profile, "USR02")

    def test_read_agr1251_xls_with_duplicate_auth_value(self) -> None:
        path = FIXTURES / "agr_1251_dup_auth_value.xls"
        self.assertTrue(path.exists(), msg=f"missing fixture: {path}")
        rows = ExcelFileReader().read(path)
        self.assertGreaterEqual(len(rows), 1)
        row = rows[0]
        self.assertEqual(str(row.get("Authorization value", "")).strip(), "SU01")
        self.assertEqual(str(row.get("Authorization value__2", "")).strip(), "SU10")

        columns = {normalize_name(key) for key in row}
        self.assertTrue(matches_column_alias(columns, "LOW"))
        self.assertTrue(matches_column_alias(columns, "HIGH"))

    def test_pipeline_read_rows_accepts_xls(self) -> None:
        path = FIXTURES / "usr02_descriptive.xls"
        rows = _read_rows(path, source_hint="USR02")
        self.assertGreaterEqual(len(rows), 1)


if __name__ == "__main__":
    unittest.main()
