"""Audited company branding: short code display IDs and WP overview header."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from src.reporting.working_paper_report import write_control_working_paper
from src.services.company_branding_service import (
    DEFAULT_COMPANY_SHORT_CODE,
    display_control_id,
    normalize_company_short_code,
    validate_company_short_code,
)


class CompanyShortCodeTests(unittest.TestCase):
    def test_display_control_id_replaces_ayalon_token(self) -> None:
        self.assertEqual(
            display_control_id("MA3-3_AYALON_14", "HCSRA"),
            "MA3-3_HCSRA_14",
        )
        self.assertEqual(
            display_control_id("MA1-1&MA7-17_AYALON_2", "HCSRA"),
            "MA1-1&MA7-17_HCSRA_2",
        )

    def test_display_control_id_keeps_ayalon_when_default(self) -> None:
        self.assertEqual(
            display_control_id("MA3-3_AYALON_14", "AYALON"),
            "MA3-3_AYALON_14",
        )
        self.assertEqual(
            display_control_id("MA3-3_AYALON_14", None),
            "MA3-3_AYALON_14",
        )

    def test_normalize_and_validate_short_code(self) -> None:
        self.assertEqual(normalize_company_short_code(" hcsra "), "HCSRA")
        self.assertEqual(normalize_company_short_code(""), DEFAULT_COMPANY_SHORT_CODE)
        self.assertEqual(validate_company_short_code("abc_12"), "ABC_12")
        with self.assertRaises(ValueError):
            validate_company_short_code("")
        with self.assertRaises(ValueError):
            validate_company_short_code("bad-code")
        with self.assertRaises(ValueError):
            validate_company_short_code("עברית")


class WorkingPaperBrandingTests(unittest.TestCase):
    def test_overview_title_control_id_and_system_name(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            logo_path = Path(temp_dir) / "logo.png"
            # Minimal valid 1x1 PNG
            logo_path.write_bytes(
                bytes.fromhex(
                    "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
                    "0000000a49444154789c63000100000500010d0a2db40000000049454e44ae426082"
                )
            )
            output = Path(temp_dir) / "wp.xlsx"
            write_control_working_paper(
                control_id="MA2-2_AYALON_6",
                summary_record={
                    "control_id": "MA2-2_AYALON_6",
                    "description": "בדיקה",
                    "check_type": "מדיניות",
                    "extraction_date": "2026-11-23",
                    "total_records": 0,
                    "finding_records": 0,
                },
                detail_rows=[],
                raw_population_rows=[],
                ipe_entries=[],
                work_environment_label="FPP - PROD",
                output_path=output,
                company_full_name='איילון חברה לביטוח בע"מ',
                company_short_code="HCSRA",
                company_logo_path=str(logo_path),
            )
            workbook = load_workbook(output)
            overview = workbook[workbook.sheetnames[0]]
            self.assertEqual(overview["A1"].value, 'איילון חברה לביטוח בע"מ')
            # Row 2 = מספר בקרה
            self.assertEqual(overview["A2"].value, "מספר בקרה")
            self.assertEqual(overview["B2"].value, "MA2-2_HCSRA_6")
            self.assertEqual(overview["A3"].value, "שם מערכת")
            self.assertEqual(overview["B3"].value, "SAP HANA Application")
            self.assertTrue(overview._images)  # logo embedded
            self.assertEqual(workbook.sheetnames[0], "MA2-2_HCSRA_6")


if __name__ == "__main__":
    unittest.main()
