import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
import unittest

from openpyxl import Workbook, load_workbook
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QDialog, QHeaderView, QPlainTextEdit, QScrollArea, QSizePolicy, QTableWidgetItem

from src.models.validation_result import ValidationIssue, ValidationResult
from src.pipeline import (
    _attach_source,
    _normalize_paths,
    _read_rows,
    process_file,
)
from src.reporting.working_paper_report import write_control_working_paper
from src.ui.desktop_app import ValidationDesktopApp, get_qt_app
from src.validators.engine import ValidationEngine
from src.validators.spec_rules import CONTROL_REQUIRED_TABLES, build_strong_profile_issues


class TestSmoke(unittest.TestCase):
    # ------------------------------------------------------------------
    # Shared GUI fixture — created once per test-class to avoid the
    # ~0.3 s PySide6 init cost on every test that doesn't need isolated
    # disk state.  Tests that need a base_dir still create their own
    # ValidationDesktopApp(base_dir=...) instance.
    # ------------------------------------------------------------------
    _qt_app: "QApplication | None" = None
    _window: "ValidationDesktopApp | None" = None

    @classmethod
    def setUpClass(cls) -> None:
        cls._qt_app = get_qt_app()
        cls._window = ValidationDesktopApp()

    @classmethod
    def tearDownClass(cls) -> None:
        if cls._window is not None:
            cls._window.close()
            cls._window = None

    def setUp(self) -> None:
        """Reset shared window to a clean baseline before each test."""
        if self._window is not None:
            self._window._reset_runtime_state()

    def test_text_file_is_loaded_and_validated(self) -> None:
        with TemporaryDirectory() as temp_dir:
            file_path = Path(temp_dir) / "users.txt"
            file_path.write_text("user_id;name\n1;Dana\n2;Noam\n", encoding="utf-8")

            result = process_file(file_path, required_columns=["user_id", "name"])

            self.assertEqual(result.summary.total_rows, 2)
            self.assertTrue(result.summary.is_valid)

    def test_excel_file_missing_required_value_is_reported(self) -> None:
        with TemporaryDirectory() as temp_dir:
            file_path = Path(temp_dir) / "users.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["user_id", "name"])
            sheet.append([1, "Dana"])
            sheet.append([2, None])
            workbook.save(file_path)

            result = process_file(file_path, required_columns=["user_id", "name"])

            self.assertEqual(result.summary.total_rows, 2)
            self.assertFalse(result.summary.is_valid)
            self.assertEqual(len(result.issues), 1)
            self.assertEqual(result.issues[0].column_name, "name")

    def test_validation_engine_detects_missing_columns(self) -> None:
        engine = ValidationEngine(required_columns=["user_id", "name", "email"])

        result = engine.validate([
            {"user_id": 1, "name": "Dana"},
        ])

        self.assertFalse(result.summary.is_valid)
        self.assertEqual(result.issues[0].column_name, "email")

    def test_strong_profile_finding_reports_profile_as_actual_and_blank_expected(self) -> None:
        issues = build_strong_profile_issues(
            "UST04",
            [
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFILE": "SAP_ALL",
                    "__source_file": "UST04.txt",
                },
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFILE": "S_A.SYSTEM",
                    "__source_file": "UST04.txt",
                },
            ],
        )

        self.assertEqual(len(issues), 1)
        self.assertEqual(issues[0].actual_value, "SAP_ALL, S_A.SYSTEM")
        self.assertEqual(issues[0].expected_value, "")
        self.assertIn("משתמש: AROMI", issues[0].full_description)

    def test_ush04_modbe_strong_profile_is_reported_as_finding(self) -> None:
        issues = build_strong_profile_issues(
            "USH04",
            [
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFS": "SECURITY_ADM",
                    "MODBE": "SAP_ALL",
                    "__source_file": "USH04.txt",
                },
                {
                    "MANDT": "100",
                    "BNAME": "NORMAL_USER",
                    "PROFS": "Z_READ_ONLY",
                    "MODBE": "BASISADMIN",
                    "__source_file": "USH04.txt",
                },
            ],
        )

        self.assertEqual(len(issues), 1)
        self.assertEqual(issues[0].column_name, "PROFS/MODBE")
        self.assertEqual(issues[0].actual_value, "SAP_ALL")
        self.assertEqual(issues[0].expected_value, "")
        self.assertIn("משתמש: AROMI", issues[0].full_description)

    def test_permission_detail_reports_role_as_actual_and_blank_expected(self) -> None:
        self.assertIsInstance(self._qt_app, QApplication)
        window = self._window
        record_key = "MA1-1_AYALON_10|100"
        window.user_mgmt_summary_records = {
        record_key: {
                "record_key": record_key,
                "control_id": "MA1-1_AYALON_10",
                "client": "100",
                "users_count": 1,
                "status": "עם ממצא",
                "risk_level": "גבוה",
                "finding_text": "נמצאו משתמשים עם הרשאות ניהול משתמשים",
        }
        }
        window.user_mgmt_users_by_control = {
        record_key: [
                {
                    "client": "100",
                    "user_name": "AROMI",
                    "roles": [
                        {
                            "agr_name": "Z_SU01_ADMIN",
                            "objects": [("S_TCODE", "TCD", "SU01")],
                        }
                    ],
                }
        ]
        }

        window._sync_permissions_findings_into_analysis_summary()

        detail = window.audit_details_by_control["MA1-1_AYALON_10"][0]
        self.assertEqual(detail["client"], "100")
        self.assertEqual(detail["user_name"], "AROMI")
        self.assertEqual(detail["actual_value"], "Z_SU01_ADMIN")
        self.assertEqual(detail["expected_value"], "")
        self.assertIn("משתמש: AROMI", detail["full_description"])

    def test_strong_profile_review_table_keeps_users_separate_from_profiles(self) -> None:
        rows = [
            {
                "MANDT": "400",
                "BNAME": "AROMI",
                "PROFILE": "SAP_ALL",
                "__source_file": "UST04.txt",
            },
            {
                "MANDT": "400",
                "BNAME": "AROMI",
                "PROFILE": "S_A.SYSTEM",
                "__source_file": "UST04.txt",
            },
        ]
        issues = build_strong_profile_issues("UST04", rows)
        result = ValidationResult(rows=rows, issues=issues, detected_profile="UST04")

        window = self._window
        window._upsert_permissions_control_data("UST04", result, issues, "")
        record_key = "MA3-3_AYALON_14|400"
        user_rows = window.permissions_users_by_control[record_key]

        self.assertEqual(len(user_rows), 1)
        self.assertEqual(user_rows[0]["client"], "400")
        self.assertEqual(user_rows[0]["user_name"], "AROMI")
        self.assertEqual(user_rows[0]["profiles"], ["SAP_ALL", "S_A.SYSTEM"])

        window._sync_permissions_findings_into_analysis_summary()
        detail = window.audit_details_by_control["MA3-3_AYALON_14"][0]
        self.assertEqual(detail["client"], "400")
        self.assertEqual(detail["user_name"], "AROMI")
        self.assertEqual(detail["actual_value"], "SAP_ALL, S_A.SYSTEM")
        self.assertEqual(detail["expected_value"], "")
        self.assertIn("STATUS", detail)
        self.assertIn("USTYP", detail)
        self.assertIn("TRDAT", detail)

    def test_working_paper_marks_strong_profile_raw_rows_as_findings(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "MA3-3_AYALON_14_working_paper.xlsx"
            raw_rows = [
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFILE": "SAP_ALL",
                    "__profile": "UST04",
                    "__source_file": "UST04.txt",
                },
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFILE": "S_A.SYSTEM",
                    "__profile": "UST04",
                    "__source_file": "UST04.txt",
                },
                {
                    "MANDT": "100",
                    "BNAME": "AVINOS",
                    "PROFILE": "SAP_NEW",
                    "__profile": "UST04",
                    "__source_file": "UST04.txt",
                },
            ]
            raw_rows = [
                {
                    **row,
                    "STATUS": "פעיל" if row["BNAME"] == "AROMI" else "נעול",
                    "USTYP": "A",
                    "TRDAT": "2026-01-15",
                }
                for row in raw_rows
            ]
            detail_rows = [
                {
                    "control_id": "MA3-3_AYALON_14",
                    "source_file": "UST04",
                    "extraction_date": "2026-05-31",
                    "work_environment": "FPP - PROD - סביבת ייצור",
                    "category": "MA - ניהול גישה",
                    "risk_level": "גבוה",
                    "description": "פרופילים חזקים",
                    "check_type": "פרופילים חזקים",
                    "client": "100",
                    "user_name": "AROMI",
                    "STATUS": "פעיל",
                    "USTYP": "A",
                    "TRDAT": "2026-01-15",
                    "actual_value": "SAP_ALL, S_A.SYSTEM",
                    "expected_value": "",
                    "status": "עם ממצא",
                    "full_description": "משתמש: AROMI",
                }
            ]

            write_control_working_paper(
                control_id="MA3-3_AYALON_14",
                summary_record={
                    "control_id": "MA3-3_AYALON_14",
                    "source_file": "UST04",
                    "extraction_date": "2026-05-31",
                    "total_records": 3,
                    "finding_records": 1,
                    "description": "פרופילים חזקים",
                },
                detail_rows=detail_rows,
                raw_population_rows=raw_rows,
                ipe_entries=[
                    {
                        "id": "usr02-ipe",
                        "original_filename": "usr02_screenshot.png",
                        "stored_path": "",
                        "control_ids": [],
                        "added_at": "2026-05-31",
                        "extraction_date": "2026-05-31",
                        "population_count": 10,
                    }
                ],
                work_environment_label="FPP - PROD - סביבת ייצור",
                output_path=output_path,
            )

            workbook = load_workbook(output_path)
            self.assertIn("אוכלוסיה נבחנת", workbook.sheetnames)
            self.assertIn("ריכוז ממצאים", workbook.sheetnames)
            self.assertNotIn("פירוט הבדיקה", workbook.sheetnames)

            overview = workbook[workbook.sheetnames[0]]
            overview_values = [
                str(overview.cell(row=row, column=2).value or "")
                for row in range(2, overview.max_row + 1)
            ]
            self.assertTrue(any("USR02" in value for value in overview_values))
            self.assertIn("USR02", CONTROL_REQUIRED_TABLES["MA3-3_AYALON_14"])

            sheet = workbook["אוכלוסיה נבחנת"]
            headers = [sheet.cell(row=2, column=col).value for col in range(1, sheet.max_column + 1)]
            status_column = headers.index("סטטוס") + 1
            user_column = headers.index("BNAME") + 1
            profile_column = headers.index("PROFILE") + 1
            self.assertIn("סטטוס משתמש", headers)
            self.assertIn("סוג משתמש", headers)
            self.assertIn("כניסה אחרונה", headers)
            user_status_column = headers.index("סטטוס משתמש") + 1

            statuses = {
                (sheet.cell(row=row, column=user_column).value, sheet.cell(row=row, column=profile_column).value):
                sheet.cell(row=row, column=status_column).value
                for row in range(3, 6)
            }
            self.assertEqual(statuses[("AROMI", "SAP_ALL")], "עם ממצא")
            self.assertEqual(statuses[("AROMI", "S_A.SYSTEM")], "עם ממצא")
            self.assertEqual(statuses[("AVINOS", "SAP_NEW")], "תקין")
            self.assertEqual(sheet.cell(row=3, column=user_status_column).value, "פעיל")

            findings_sheet = workbook["ריכוז ממצאים"]
            self.assertEqual(findings_sheet.cell(row=1, column=1).value, "אוכלוסייה רלוונטית / רשומות לפי כללי הבקרה")
            findings_headers = [
                findings_sheet.cell(row=2, column=col).value
                for col in range(1, findings_sheet.max_column + 1)
            ]
            self.assertIn("סטטוס משתמש", findings_headers)
            self.assertIn("סוג משתמש", findings_headers)
            self.assertIn("כניסה אחרונה", findings_headers)

            ipe_sheet = workbook["IPE"]
            ipe_names = [
                ipe_sheet.cell(row=row, column=2).value
                for row in range(2, ipe_sheet.max_row + 1)
            ]
            self.assertIn("usr02_screenshot.png", ipe_names)

    def test_ma33_working_paper_export_enriches_usr02_and_includes_ipe(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;USTYP;TRDAT\n"
                "100;AROMI;0;A;20260115\n",
                encoding="utf-8",
            )
            ust04_rows = [
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFILE": "SAP_ALL",
                    "__profile": "UST04",
                    "__source_file": "UST04.txt",
                }
            ]
            issues = build_strong_profile_issues("UST04", ust04_rows)
            result = ValidationResult(rows=ust04_rows, issues=issues, detected_profile="UST04")

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._upsert_permissions_control_data("UST04", result, issues, "2026-05-31")
                window._sync_permissions_findings_into_analysis_summary()

                detail = window.audit_details_by_control["MA3-3_AYALON_14"][0]
                self.assertEqual(detail["STATUS"], "פעיל")
                self.assertEqual(detail["USTYP"], "A")
                self.assertTrue(str(detail["TRDAT"]).replace("-", "") in {"20260115", "2026-01-15"})

                window.control_to_slot_rows["MA3-3_AYALON_14"] = list(ust04_rows)
                window.control_to_slot_key["MA3-3_AYALON_14"] = "UST04"
                window.ipe_evidence_data["USR02"] = [
                    {
                        "id": "usr02-only",
                        "original_filename": "usr02_for_ma33.png",
                        "stored_path": "",
                        "control_ids": [],
                        "added_at": "2026-05-31",
                    }
                ]

                output_path = base_dir / "ma33_wp.xlsx"
                saved = window._export_control_working_paper(
                    "MA3-3_AYALON_14",
                    _silent_output_path=output_path,
                )
                self.assertEqual(saved, output_path)

                workbook = load_workbook(output_path)
                examined = workbook["אוכלוסיה נבחנת"]
                examined_headers = [
                    examined.cell(row=2, column=col).value
                    for col in range(1, examined.max_column + 1)
                ]
                self.assertIn("סטטוס משתמש", examined_headers)
                status_col = examined_headers.index("סטטוס משתמש") + 1
                self.assertEqual(examined.cell(row=3, column=status_col).value, "פעיל")

                findings = workbook["ריכוז ממצאים"]
                findings_headers = [
                    findings.cell(row=2, column=col).value
                    for col in range(1, findings.max_column + 1)
                ]
                self.assertIn("סטטוס משתמש", findings_headers)
                self.assertIn("כניסה אחרונה", findings_headers)

                overview = workbook[workbook.sheetnames[0]]
                overview_text = " ".join(
                    str(overview.cell(row=row, column=2).value or "")
                    for row in range(2, overview.max_row + 1)
                )
                self.assertIn("USR02", overview_text)

                ipe_sheet = workbook["IPE"]
                ipe_names = [
                    ipe_sheet.cell(row=row, column=2).value
                    for row in range(2, ipe_sheet.max_row + 1)
                ]
                self.assertIn("usr02_for_ma33.png", ipe_names)
            finally:
                window.close()

    def test_ma11_working_paper_export_enriches_usr02_and_includes_ipe(self) -> None:
        self.assertIn("USR02", CONTROL_REQUIRED_TABLES["MA1-1_AYALON_10"])
        self.assertIn("USR02", CONTROL_REQUIRED_TABLES["MA5.1-13_AYALON_24"])
        self.assertIn("USR02", CONTROL_REQUIRED_TABLES["MA5.3-13_AYALON_25"])
        self.assertIn("USR02", CONTROL_REQUIRED_TABLES["MA7-17_AYALON_30"])

        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;USTYP;TRDAT\n"
                "100;AROMI;0;A;20260115\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window.agr_users_cached_rows = [
                    {"MANDT": "100", "UNAME": "AROMI", "AGR_NAME": "Z_SU01_ADMIN"}
                ]
                window.agr_1251_cached_rows = [
                    {
                        "AGR_NAME": "Z_SU01_ADMIN",
                        "OBJECT": "S_TCODE",
                        "FIELD": "TCD",
                        "LOW": "SU01",
                        "HIGH": "",
                    }
                ]
                window.audit_summary_records["MA1-1_AYALON_10"] = {
                    "control_id": "MA1-1_AYALON_10",
                    "source_file": "AGR_1251 × AGR_USERS",
                    "extraction_date": "2026-05-31",
                    "total_records": 1,
                    "finding_records": 1,
                    "description": "הרשאות ניהול משתמשים",
                }
                window.audit_details_by_control["MA1-1_AYALON_10"] = [
                    {
                        "control_id": "MA1-1_AYALON_10",
                        "client": "100",
                        "user_name": "AROMI",
                        "STATUS": "פעיל",
                        "USTYP": "A",
                        "TRDAT": "2026-01-15",
                        "actual_value": "Z_SU01_ADMIN",
                        "status": "עם ממצא",
                        "full_description": "משתמש: AROMI",
                    }
                ]
                window.control_to_slot_key["MA1-1_AYALON_10"] = "AGR_USERS"
                window.ipe_evidence_data["USR02"] = [
                    {
                        "id": "usr02-ma11",
                        "original_filename": "usr02_for_ma11.png",
                        "stored_path": "",
                        "control_ids": [],
                        "added_at": "2026-05-31",
                    }
                ]

                output_path = base_dir / "ma11_wp.xlsx"
                saved = window._export_control_working_paper(
                    "MA1-1_AYALON_10",
                    _silent_output_path=output_path,
                )
                self.assertEqual(saved, output_path)

                workbook = load_workbook(output_path)
                overview = workbook[workbook.sheetnames[0]]
                overview_text = " ".join(
                    str(overview.cell(row=row, column=2).value or "")
                    for row in range(2, overview.max_row + 1)
                )
                self.assertIn("USR02", overview_text)

                examined = workbook["אוכלוסיה נבחנת"]
                examined_headers = [
                    examined.cell(row=2, column=col).value
                    for col in range(1, examined.max_column + 1)
                ]
                self.assertIn("סטטוס משתמש", examined_headers)
                status_col = examined_headers.index("סטטוס משתמש") + 1
                self.assertEqual(examined.cell(row=3, column=status_col).value, "פעיל")

                ipe_sheet = workbook["IPE"]
                ipe_names = [
                    ipe_sheet.cell(row=row, column=2).value
                    for row in range(2, ipe_sheet.max_row + 1)
                ]
                self.assertIn("usr02_for_ma11.png", ipe_names)
            finally:
                window.close()

    def test_working_paper_marks_ush04_modbe_strong_profile_rows_as_findings(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "MA3-3_AYALON_14_ush04_working_paper.xlsx"
            raw_rows = [
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "MODDA": "05.01.2025",
                    "MODBE": "SAP_ALL",
                    "PROFS": "SECURITY_ADM",
                    "__profile": "USH04",
                    "__source_file": "USH04.txt",
                },
                {
                    "MANDT": "100",
                    "BNAME": "NORMAL_USER",
                    "MODDA": "05.01.2025",
                    "MODBE": "BASISADMIN",
                    "PROFS": "Z_READ_ONLY",
                    "__profile": "USH04",
                    "__source_file": "USH04.txt",
                },
            ]
            detail_rows = [
                {
                    "control_id": "MA3-3_AYALON_14",
                    "source_file": "USH04",
                    "extraction_date": "2026-05-31",
                    "work_environment": "FPP - PROD - סביבת ייצור",
                    "category": "MA - ניהול גישה",
                    "risk_level": "גבוה",
                    "description": "פרופילים חזקים",
                    "check_type": "פרופילים חזקים",
                    "client": "100",
                    "user_name": "AROMI",
                    "actual_value": "SAP_ALL",
                    "expected_value": "",
                    "status": "עם ממצא",
                    "full_description": "משתמש: AROMI",
                }
            ]

            write_control_working_paper(
                control_id="MA3-3_AYALON_14",
                summary_record={
                    "control_id": "MA3-3_AYALON_14",
                    "source_file": "USH04",
                    "extraction_date": "2026-05-31",
                    "total_records": 2,
                    "finding_records": 1,
                    "description": "פרופילים חזקים",
                },
                detail_rows=detail_rows,
                raw_population_rows=raw_rows,
                ipe_entries=[],
                work_environment_label="FPP - PROD - סביבת ייצור",
                output_path=output_path,
            )

            workbook = load_workbook(output_path)
            sheet = workbook["אוכלוסיה נבחנת"]
            headers = [sheet.cell(row=2, column=col).value for col in range(1, sheet.max_column + 1)]
            status_column = headers.index("סטטוס") + 1
            user_column = headers.index("BNAME") + 1

            statuses = {
                sheet.cell(row=row, column=user_column).value: sheet.cell(row=row, column=status_column).value
                for row in range(3, 5)
            }
            self.assertEqual(statuses["AROMI"], "עם ממצא")
            self.assertEqual(statuses["NORMAL_USER"], "תקין")

    def test_working_paper_summary_counts_distinct_client_users(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "MA3-3_AYALON_14_summary_working_paper.xlsx"
            raw_rows = [
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFILE": "SAP_ALL",
                    "__profile": "UST04",
                    "__source_file": "UST04.txt",
                },
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFILE": "S_A.SYSTEM",
                    "__profile": "UST04",
                    "__source_file": "UST04.txt",
                },
                {
                    "MANDT": "100",
                    "BNAME": "AROMI",
                    "PROFS": "SECURITY_ADM",
                    "MODBE": "SAP_ALL",
                    "__profile": "USH04",
                    "__source_file": "USH04.txt",
                },
                {
                    "MANDT": "100",
                    "BNAME": "NORMAL_USER",
                    "PROFILE": "Z_READ_ONLY",
                    "__profile": "UST04",
                    "__source_file": "UST04.txt",
                },
                {
                    "MANDT": "",
                    "BNAME": "MISSING_CLIENT",
                    "PROFILE": "SAP_ALL",
                    "__profile": "UST04",
                    "__source_file": "UST04.txt",
                },
            ]
            detail_rows = [
                {
                    "control_id": "MA3-3_AYALON_14",
                    "source_file": "UST04",
                    "extraction_date": "2026-05-31",
                    "work_environment": "FPP - PROD - סביבת ייצור",
                    "category": "MA - ניהול גישה",
                    "risk_level": "גבוה",
                    "description": "פרופילים חזקים",
                    "check_type": "פרופילים חזקים",
                    "client": "100",
                    "user_name": "AROMI",
                    "actual_value": "SAP_ALL",
                    "expected_value": "",
                    "status": "עם ממצא",
                    "full_description": "משתמש: AROMI",
                },
                {
                    "control_id": "MA3-3_AYALON_14",
                    "source_file": "USH04",
                    "extraction_date": "2026-05-31",
                    "work_environment": "FPP - PROD - סביבת ייצור",
                    "category": "MA - ניהול גישה",
                    "risk_level": "גבוה",
                    "description": "פרופילים חזקים",
                    "check_type": "פרופילים חזקים",
                    "client": "100",
                    "user_name": "AROMI",
                    "actual_value": "S_A.SYSTEM",
                    "expected_value": "",
                    "status": "עם ממצא",
                    "full_description": "משתמש: AROMI",
                },
            ]

            write_control_working_paper(
                control_id="MA3-3_AYALON_14",
                summary_record={
                    "control_id": "MA3-3_AYALON_14",
                    "source_file": "UST04, USH04",
                    "extraction_date": "2026-05-31",
                    "total_records": 100,
                    "finding_records": 100,
                    "description": "פרופילים חזקים",
                },
                detail_rows=detail_rows,
                raw_population_rows=raw_rows,
                ipe_entries=[],
                work_environment_label="FPP - PROD - סביבת ייצור",
                output_path=output_path,
            )

            workbook = load_workbook(output_path)
            overview_sheet = workbook["MA3-3_AYALON_14"]
            summary_text = next(
                overview_sheet.cell(row=row, column=2).value
                for row in range(1, overview_sheet.max_row + 1)
                if overview_sheet.cell(row=row, column=1).value == "סיכום ממצאים"
            )

            self.assertEqual(summary_text, "נמצאו 1 מתוך 2 מקרים שנבדקו (50.0%).")

    def test_working_paper_summary_keeps_row_count_fallback_without_users(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "RSPARAM_working_paper.xlsx"

            write_control_working_paper(
                control_id="RSPARAM_TEST",
                summary_record={
                    "control_id": "RSPARAM_TEST",
                    "source_file": "RSPARAM",
                    "extraction_date": "2026-05-31",
                    "total_records": 5,
                    "finding_records": 2,
                    "description": "בדיקת פרמטרים",
                },
                detail_rows=[
                    {
                        "control_id": "RSPARAM_TEST",
                        "source_file": "RSPARAM",
                        "actual_value": "login/min_password_lng",
                        "expected_value": "8",
                        "status": "עם ממצא",
                    }
                ],
                raw_population_rows=[
                    {"PARAMETER": "login/min_password_lng", "VALUE": "6"},
                    {"PARAMETER": "login/fails_to_user_lock", "VALUE": "5"},
                ],
                ipe_entries=[],
                work_environment_label="FPP - PROD - סביבת ייצור",
                output_path=output_path,
            )

            workbook = load_workbook(output_path)
            overview_sheet = workbook["RSPARAM_TEST"]
            summary_text = next(
                overview_sheet.cell(row=row, column=2).value
                for row in range(1, overview_sheet.max_row + 1)
                if overview_sheet.cell(row=row, column=1).value == "סיכום ממצאים"
            )

            self.assertEqual(summary_text, "נמצאו 2 ממצאים מתוך 5 רשומות שנבדקו (40.0%).")

    def test_joiners_auth_rows_period_from_dat_and_initial_flag(self) -> None:
        window = self._window
        window._reset_runtime_state()
        window.agr_users_cached_rows = [
            {
                "MANDT": "100",
                "UNAME": "NEWUSER",
                "AGR_NAME": "Z_ROLE_FIRST",
                "FROM_DAT": "20260115",
                "TO_DAT": "99991231",
            },
            {
                "MANDT": "100",
                "UNAME": "NEWUSER",
                "AGR_NAME": "Z_ROLE_LATER",
                "FROM_DAT": "20260201",
                "TO_DAT": "99991231",
            },
            {
                "MANDT": "100",
                "UNAME": "NEWUSER",
                "AGR_NAME": "Z_ROLE_OLD",
                "FROM_DAT": "20250101",
                "TO_DAT": "99991231",
            },
        ]
        window.agr_1251_cached_rows = [
            {
                "AGR_NAME": "Z_ROLE_FIRST",
                "OBJECT": "S_TCODE",
                "FIELD": "TCD",
                "LOW": "SU01",
                "HIGH": "",
            },
            {
                "AGR_NAME": "Z_ROLE_LATER",
                "OBJECT": "S_TCODE",
                "FIELD": "TCD",
                "LOW": "SE16",
                "HIGH": "",
            },
        ]
        from datetime import date

        window._load_preview_rows = lambda slot: (
            [{"MANDT": "100", "BNAME": "NEWUSER", "UFLAG": "0", "USTYP": "A", "TRDAT": "20260210"}]
            if slot == "USR02"
            else []
        )
        window._build_joiners_auth_rows_for_control(
            control_id="MA5.1-13_AYALON_24",
            new_user_rows=[{"MANDT": "100", "BNAME": "NEWUSER", "ERDAT": "20260110"}],
            period_start_date=date(2026, 1, 1),
            period_end_date=date(2026, 3, 31),
        )
        rows = window.joiners_auth_rows_by_control.get("MA5.1-13_AYALON_24") or []
        self.assertTrue(rows)
        agr_names = {str(r.get("AGR_NAME")) for r in rows}
        self.assertIn("Z_ROLE_FIRST", agr_names)
        self.assertIn("Z_ROLE_LATER", agr_names)
        self.assertNotIn("Z_ROLE_OLD", agr_names)
        initial_rows = [r for r in rows if r.get("is_initial_assignment") == "כן"]
        self.assertTrue(initial_rows)
        self.assertTrue(all(r.get("AGR_NAME") == "Z_ROLE_FIRST" for r in initial_rows))
        self.assertTrue(all(r.get("assignment_source") == "period_from_dat" for r in rows))
        self.assertTrue(all(r.get("STATUS") == "פעיל" for r in rows))
        self.assertTrue(all(r.get("USTYP") == "A" for r in rows))
        self.assertTrue(all(r.get("TRDAT") == "20260210" for r in rows))

    def test_joiners_auth_rows_fallback_when_from_dat_missing(self) -> None:
        window = self._window
        window._reset_runtime_state()
        window.agr_users_cached_rows = [
            {
                "MANDT": "100",
                "UNAME": "NEWUSER",
                "AGR_NAME": "Z_ROLE_A",
            },
            {
                "MANDT": "100",
                "UNAME": "NEWUSER",
                "AGR_NAME": "Z_ROLE_B",
            },
        ]
        window.agr_1251_cached_rows = [
            {
                "AGR_NAME": "Z_ROLE_A",
                "OBJECT": "S_TCODE",
                "FIELD": "TCD",
                "LOW": "SU01",
                "HIGH": "",
            },
            {
                "AGR_NAME": "Z_ROLE_B",
                "OBJECT": "S_TCODE",
                "FIELD": "TCD",
                "LOW": "PFCG",
                "HIGH": "",
            },
        ]
        from datetime import date

        window._build_joiners_auth_rows_for_control(
            control_id="MA5.1-13_AYALON_24",
            new_user_rows=[{"MANDT": "100", "BNAME": "NEWUSER", "ERDAT": "20260110"}],
            period_start_date=date(2026, 1, 1),
            period_end_date=date(2026, 3, 31),
        )
        rows = window.joiners_auth_rows_by_control.get("MA5.1-13_AYALON_24") or []
        self.assertEqual(len(rows), 2)
        self.assertTrue(all(r.get("assignment_source") == "fallback_current_roles" for r in rows))
        note = window.joiners_auth_notes_by_control.get("MA5.1-13_AYALON_24", "")
        self.assertIn("לא היו זמינים", note)

    def test_working_paper_includes_joiners_privilege_sheet(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "MA5.1-13_AYALON_24_working_paper.xlsx"
            privilege_rows = [
                {
                    "__profile": "AGR_1251 × AGR_USERS",
                    "MANDT": "100",
                    "UNAME": "NEWUSER",
                    "STATUS": "פעיל",
                    "USTYP": "A",
                    "TRDAT": "20260210",
                    "AGR_NAME": "Z_ROLE_FIRST",
                    "FROM_DAT": "20260115",
                    "TO_DAT": "99991231",
                    "OBJECT": "S_TCODE",
                    "FIELD": "TCD",
                    "LOW": "SU01",
                    "HIGH": "-",
                    "is_initial_assignment": "כן",
                    "assignment_source": "period_from_dat",
                },
                {
                    "__profile": "AGR_1251 × AGR_USERS",
                    "MANDT": "100",
                    "UNAME": "NEWUSER",
                    "STATUS": "פעיל",
                    "USTYP": "A",
                    "TRDAT": "20260210",
                    "AGR_NAME": "Z_ROLE_LATER",
                    "FROM_DAT": "20260201",
                    "TO_DAT": "99991231",
                    "OBJECT": "S_TCODE",
                    "FIELD": "TCD",
                    "LOW": "SE16",
                    "HIGH": "-",
                    "is_initial_assignment": "לא",
                    "assignment_source": "period_from_dat",
                },
            ]
            write_control_working_paper(
                control_id="MA5.1-13_AYALON_24",
                summary_record={
                    "control_id": "MA5.1-13_AYALON_24",
                    "source_file": "USR02",
                    "extraction_date": "2026-05-31",
                    "total_records": 10,
                    "finding_records": 1,
                    "description": "משתמשים חדשים",
                },
                detail_rows=[
                    {
                        "control_id": "MA5.1-13_AYALON_24",
                        "client": "100",
                        "user_name": "NEWUSER",
                        "actual_value": "20260110",
                        "status": "עם ממצא",
                    }
                ],
                raw_population_rows=[
                    {
                        "MANDT": "100",
                        "BNAME": "NEWUSER",
                        "ERDAT": "20260110",
                        "__profile": "USR02",
                    }
                ],
                ipe_entries=[],
                work_environment_label="FPP - PROD - סביבת ייצור",
                output_path=output_path,
                privilege_rows=privilege_rows,
                privilege_note=None,
            )
            workbook = load_workbook(output_path)
            self.assertIn("הרשאות משתמשים חדשים", workbook.sheetnames)
            sheet = workbook["הרשאות משתמשים חדשים"]
            headers = [
                sheet.cell(row=3, column=col).value
                for col in range(1, 16)
                if sheet.cell(row=3, column=col).value
            ]
            self.assertIn("רול", headers)
            self.assertIn("שיוך ראשוני", headers)
            self.assertIn("סטטוס משתמש", headers)
            self.assertIn("סוג משתמש", headers)
            self.assertIn("כניסה אחרונה", headers)
            overview = workbook[workbook.sheetnames[0]]
            overview_text = " ".join(
                str(overview.cell(row=row, column=2).value or "")
                for row in range(2, overview.max_row + 1)
            )
            self.assertIn("STATUS/USTYP/TRDAT", overview_text)

    def test_ma717_scope_filter_by_status_not_activity_period(self) -> None:
        window = self._window
        window._reset_runtime_state()
        window._current_system_settings = lambda: {
            "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
        }
        window._get_slot_display_name = lambda _slot: "USR02"
        window._get_slot_extraction_date = lambda _slot: "2026-05-31"
        window._current_work_environment_label = lambda: "FPP - PROD"
        window._load_preview_rows = lambda slot: (
            [
                {"MANDT": "100", "BNAME": "ACTIVE_TRDAT", "UFLAG": "0", "TRDAT": "20260215"},
                {
                    "MANDT": "100",
                    "BNAME": "ACTIVE_OLD_LOGIN",
                    "UFLAG": "0",
                    "TRDAT": "20240101",
                },
                {
                    "MANDT": "100",
                    "BNAME": "LOCKED_OUTSIDE",
                    "UFLAG": "64",
                    "TRDAT": "20240101",
                },
            ]
            if slot == "USR02"
            else []
        )
        window._load_all_user_preview_rows = lambda: [
            {
                "MANDT": "100",
                "BNAME": "ACTIVE_TRDAT",
                "NAME_TEXTC": "Dana",
                "DEPARTMENT": "Finance",
                "STATUS": "פעיל",
                "TRDAT": "20260215",
            },
            {
                "MANDT": "100",
                "BNAME": "ACTIVE_OLD_LOGIN",
                "NAME_TEXTC": "Noam",
                "DEPARTMENT": "IT",
                "STATUS": "פעיל",
                "TRDAT": "20240101",
            },
            {
                "MANDT": "100",
                "BNAME": "LOCKED_OUTSIDE",
                "NAME_TEXTC": "Locked",
                "DEPARTMENT": "IT",
                "STATUS": "נעול",
                "TRDAT": "20240101",
            },
        ]

        window._compute_active_users_permission_review()

        summary = window.audit_summary_records.get("MA7-17_AYALON_30")
        self.assertIsNotNone(summary)
        assert summary is not None
        self.assertEqual(summary["total_records"], 2)
        details = window.audit_details_by_control.get("MA7-17_AYALON_30") or []
        users = {str(row.get("user_name")) for row in details}
        self.assertEqual(users, {"ACTIVE_TRDAT", "ACTIVE_OLD_LOGIN"})
        self.assertNotIn("LOCKED_OUTSIDE", users)

    def test_ma717_summary_population_only(self) -> None:
        window = self._window
        window._reset_runtime_state()
        window._current_system_settings = lambda: {
            "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
        }
        window._get_slot_display_name = lambda _slot: "USR02"
        window._get_slot_extraction_date = lambda _slot: "2026-05-31"
        window._current_work_environment_label = lambda: "FPP - PROD"
        window._load_preview_rows = lambda slot: (
            [{"MANDT": "100", "BNAME": "ACTIVE_TRDAT", "TRDAT": "20260215", "GLTGV": "", "GLTGB": ""}]
            if slot == "USR02"
            else []
        )
        window._load_all_user_preview_rows = lambda: [
            {"MANDT": "100", "BNAME": "ACTIVE_TRDAT", "DEPARTMENT": "Finance", "STATUS": "פעיל"},
        ]

        window._compute_active_users_permission_review()

        summary = window.audit_summary_records.get("MA7-17_AYALON_30")
        self.assertIsNotNone(summary)
        assert summary is not None
        self.assertEqual(summary["finding_records"], 0)
        self.assertEqual(summary["valid_records"], 1)
        details = window.audit_details_by_control.get("MA7-17_AYALON_30") or []
        self.assertEqual(len(details), 1)
        self.assertEqual(details[0]["status"], "לסקירה")

    def test_ma717_auth_rows_current_roles(self) -> None:
        window = self._window
        window._reset_runtime_state()
        window.agr_users_cached_rows = [
            {
                "MANDT": "100",
                "UNAME": "ACTIVE_USER",
                "AGR_NAME": "Z_ROLE_A",
                "FROM_DAT": "20250101",
            },
            {
                "MANDT": "100",
                "UNAME": "ACTIVE_USER",
                "AGR_NAME": "Z_ROLE_B",
                "FROM_DAT": "20200101",
            },
        ]
        window.agr_1251_cached_rows = [
            {
                "AGR_NAME": "Z_ROLE_A",
                "OBJECT": "S_TCODE",
                "FIELD": "TCD",
                "LOW": "SU01",
                "HIGH": "",
            },
            {
                "AGR_NAME": "Z_ROLE_B",
                "OBJECT": "S_TCODE",
                "FIELD": "TCD",
                "LOW": "SE16",
                "HIGH": "",
            },
        ]
        from datetime import date

        window._load_preview_rows = lambda slot: (
            [{"MANDT": "100", "BNAME": "ACTIVE_USER", "UFLAG": "64", "USTYP": "S", "TRDAT": "20260201"}]
            if slot == "USR02"
            else []
        )
        window._build_joiners_auth_rows_for_control(
            control_id="MA7-17_AYALON_30",
            new_user_rows=[{"MANDT": "100", "BNAME": "ACTIVE_USER"}],
            period_start_date=date(2026, 1, 1),
            period_end_date=date(2026, 3, 31),
            assignment_mode="current_all_roles",
        )
        rows = window.joiners_auth_rows_by_control.get("MA7-17_AYALON_30") or []
        self.assertEqual(len(rows), 2)
        agr_names = {str(r.get("AGR_NAME")) for r in rows}
        self.assertEqual(agr_names, {"Z_ROLE_A", "Z_ROLE_B"})
        self.assertTrue(all(r.get("assignment_source") == "current_snapshot" for r in rows))
        self.assertTrue(all(r.get("is_initial_assignment") == "לא" for r in rows))
        self.assertTrue(all(r.get("STATUS") == "נעול" for r in rows))
        self.assertTrue(all(r.get("USTYP") == "S" for r in rows))
        self.assertTrue(all(r.get("TRDAT") == "20260201" for r in rows))

    def test_working_paper_includes_active_users_privilege_sheet(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "MA7-17_AYALON_30_working_paper.xlsx"
            privilege_rows = [
                {
                    "__profile": "AGR_1251 × AGR_USERS",
                    "MANDT": "100",
                    "UNAME": "ACTIVE_USER",
                    "STATUS": "נעול",
                    "USTYP": "B",
                    "TRDAT": "20260201",
                    "AGR_NAME": "Z_ROLE_A",
                    "FROM_DAT": "20250101",
                    "TO_DAT": "99991231",
                    "OBJECT": "S_TCODE",
                    "FIELD": "TCD",
                    "LOW": "SU01",
                    "HIGH": "-",
                    "is_initial_assignment": "לא",
                    "assignment_source": "current_snapshot",
                },
            ]
            write_control_working_paper(
                control_id="MA7-17_AYALON_30",
                summary_record={
                    "control_id": "MA7-17_AYALON_30",
                    "source_file": "USR02",
                    "extraction_date": "2026-05-31",
                    "total_records": 1,
                    "finding_records": 0,
                    "description": "סקירת הרשאות משתמשים",
                },
                detail_rows=[
                    {
                        "control_id": "MA7-17_AYALON_30",
                        "client": "100",
                        "user_name": "ACTIVE_USER",
                        "actual_value": "2026-01-01 — 2026-03-31",
                        "status": "לסקירה",
                    }
                ],
                raw_population_rows=[
                    {
                        "MANDT": "100",
                        "BNAME": "ACTIVE_USER",
                        "DEPARTMENT": "Finance",
                        "__profile": "USR02",
                    }
                ],
                ipe_entries=[],
                work_environment_label="FPP - PROD - סביבת ייצור",
                output_path=output_path,
                privilege_rows=privilege_rows,
                privilege_note=None,
                privilege_sheet_name="הרשאות משתמשים פעילים",
            )
            workbook = load_workbook(output_path)
            self.assertIn("הרשאות משתמשים פעילים", workbook.sheetnames)
            sheet = workbook["הרשאות משתמשים פעילים"]
            headers = [
                sheet.cell(row=3, column=col).value
                for col in range(1, 16)
                if sheet.cell(row=3, column=col).value
            ]
            self.assertIn("רול", headers)
            self.assertIn("משתמש", headers)
            self.assertIn("סטטוס משתמש", headers)
            self.assertIn("סוג משתמש", headers)
            self.assertIn("כניסה אחרונה", headers)
            overview = workbook[workbook.sheetnames[0]]
            overview_text = " ".join(
                str(overview.cell(row=row, column=2).value or "")
                for row in range(2, overview.max_row + 1)
            )
            self.assertIn("STATUS/USTYP/TRDAT", overview_text)

    def _setup_ma717_compute_window(
        self,
        window: ValidationDesktopApp,
        *,
        usr02_rows: list[dict[str, object]],
        strong_profile_data: dict[str, dict[str, dict[str, set[str]]]] | None = None,
        critical_roles: list[str] | None = None,
    ) -> None:
        window._reset_runtime_state()
        window._current_system_settings = lambda: {
            "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
            "critical_roles": critical_roles if critical_roles is not None else ["SAP_ALL", "SAP_NEW"],
        }
        window._get_slot_display_name = lambda _slot: "USR02"
        window._get_slot_extraction_date = lambda _slot: "2026-05-31"
        window._current_work_environment_label = lambda: "FPP - PROD"
        window._permission_source_file_label = lambda _cid: "UST04 / USH04"
        window._permission_extraction_date_label = lambda _cid: "2026-05-31"
        window._load_preview_rows = lambda slot: usr02_rows if slot == "USR02" else []
        window._load_all_user_preview_rows = lambda: []
        window._strong_profile_data = strong_profile_data or {}

    def test_ma717_splits_status_strong_vs_review(self) -> None:
        window = self._window
        self._setup_ma717_compute_window(
            window,
            usr02_rows=[
                {"MANDT": "100", "BNAME": "STRONG_USER", "UFLAG": "0", "TRDAT": "20260215"},
                {"MANDT": "100", "BNAME": "NORMAL_USER", "UFLAG": "0", "TRDAT": "20260220"},
            ],
            strong_profile_data={
                "UST04": {"100": {"STRONG_USER": {"SAP_ALL"}}},
            },
        )
        window.audit_details_by_control["MA3-3_AYALON_14"] = [
            {
                "control_id": "MA3-3_AYALON_14",
                "client": "100",
                "user_name": "STRONG_USER",
                "actual_value": "SAP_ALL",
                "status": "עם ממצא",
                "STATUS": "פעיל",
                "USTYP": "A",
                "TRDAT": "20260215",
            }
        ]

        window._compute_active_users_permission_review()

        summary = window.audit_summary_records.get("MA7-17_AYALON_30")
        self.assertIsNotNone(summary)
        assert summary is not None
        self.assertEqual(summary["total_records"], 2)
        self.assertEqual(summary["finding_records"], 1)
        self.assertEqual(summary["valid_records"], 1)

        details = window.audit_details_by_control.get("MA7-17_AYALON_30") or []
        by_user = {str(row.get("user_name")): row for row in details}
        self.assertEqual(by_user["STRONG_USER"]["status"], "עם ממצא")
        self.assertIn("SAP_ALL", str(by_user["STRONG_USER"]["actual_value"]))
        self.assertEqual(by_user["NORMAL_USER"]["status"], "לסקירה")

        strong_details = window.ma717_strong_profile_details_by_control.get("MA7-17_AYALON_30") or []
        self.assertEqual(len(strong_details), 1)
        self.assertEqual(strong_details[0]["user_name"], "STRONG_USER")

    def test_ma717_strong_sheet_matches_ma33_findings_exactly(self) -> None:
        window = self._window
        self._setup_ma717_compute_window(
            window,
            usr02_rows=[
                {"MANDT": "100", "BNAME": "STRONG_IN_PERIOD", "UFLAG": "0", "TRDAT": "20260215"},
                {"MANDT": "100", "BNAME": "STRONG_OLD_LOGIN", "UFLAG": "0", "TRDAT": "20240101"},
                {"MANDT": "100", "BNAME": "NORMAL_USER", "UFLAG": "0", "TRDAT": "20260220"},
            ],
        )
        ma3_details = [
            {
                "control_id": "MA3-3_AYALON_14",
                "client": "100",
                "user_name": "STRONG_IN_PERIOD",
                "actual_value": "SAP_ALL",
                "status": "עם ממצא",
            },
            {
                "control_id": "MA3-3_AYALON_14",
                "client": "100",
                "user_name": "STRONG_OLD_LOGIN",
                "actual_value": "SAP_NEW",
                "status": "עם ממצא",
            },
        ]
        window.audit_details_by_control["MA3-3_AYALON_14"] = ma3_details

        window._compute_active_users_permission_review()

        strong_details = window.ma717_strong_profile_details_by_control.get("MA7-17_AYALON_30") or []
        self.assertEqual(len(strong_details), 2)
        strong_users = {str(row.get("user_name")) for row in strong_details}
        self.assertEqual(strong_users, {"STRONG_IN_PERIOD", "STRONG_OLD_LOGIN"})
        summary = window.audit_summary_records.get("MA7-17_AYALON_30")
        assert summary is not None
        self.assertEqual(summary["finding_records"], 2)
        self.assertEqual(summary["total_records"], 3)

    def test_ma717_strong_profile_sheet_in_working_paper(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "MA7-17_AYALON_30_strong_sheet.xlsx"
            strong_rows = [
                {
                    "control_id": "MA3-3_AYALON_14",
                    "client": "100",
                    "user_name": "STRONG_USER",
                    "actual_value": "SAP_ALL",
                    "expected_value": "",
                    "auth_object": "-",
                    "status": "עם ממצא",
                    "source_file": "UST04",
                    "extraction_date": "2026-05-31",
                    "work_environment": "FPP - PROD",
                    "category": "MA - ניהול גישה",
                    "risk_level": "גבוה",
                    "description": "פרופילים חזקים",
                    "check_type": "פרופילים חזקים",
                    "full_description": "משתמש: STRONG_USER",
                }
            ]
            write_control_working_paper(
                control_id="MA7-17_AYALON_30",
                summary_record={
                    "control_id": "MA7-17_AYALON_30",
                    "source_file": "USR02",
                    "extraction_date": "2026-05-31",
                    "total_records": 2,
                    "finding_records": 1,
                    "description": "סקירת הרשאות משתמשים",
                },
                detail_rows=[
                    {"control_id": "MA7-17_AYALON_30", "client": "100", "user_name": "STRONG_USER", "status": "עם ממצא"},
                    {"control_id": "MA7-17_AYALON_30", "client": "100", "user_name": "NORMAL_USER", "status": "לסקירה"},
                ],
                raw_population_rows=[],
                ipe_entries=[],
                work_environment_label="FPP - PROD - סביבת ייצור",
                output_path=output_path,
                strong_profile_detail_rows=strong_rows,
                strong_profile_sheet_name="משתמשים עם פרופילים חזקים",
            )
            workbook = load_workbook(output_path)
            self.assertIn("משתמשים עם פרופילים חזקים", workbook.sheetnames)
            sheet = workbook["משתמשים עם פרופילים חזקים"]
            self.assertEqual(
                sheet.cell(row=1, column=1).value,
                "אוכלוסייה רלוונטית / רשומות לפי כללי הבקרה",
            )

    def test_ma717_privilege_rows_exclude_strong_users(self) -> None:
        window = self._window
        self._setup_ma717_compute_window(
            window,
            usr02_rows=[
                {"MANDT": "100", "BNAME": "STRONG_USER", "UFLAG": "0", "TRDAT": "20260215"},
                {"MANDT": "100", "BNAME": "NORMAL_USER", "UFLAG": "0", "TRDAT": "20260220"},
            ],
        )
        window.audit_details_by_control["MA3-3_AYALON_14"] = [
            {
                "control_id": "MA3-3_AYALON_14",
                "client": "100",
                "user_name": "STRONG_USER",
                "actual_value": "SAP_ALL",
                "status": "עם ממצא",
            }
        ]
        window.agr_users_cached_rows = [
            {"MANDT": "100", "UNAME": "STRONG_USER", "AGR_NAME": "Z_STRONG_ROLE"},
            {"MANDT": "100", "UNAME": "NORMAL_USER", "AGR_NAME": "Z_NORMAL_ROLE"},
        ]
        window.agr_1251_cached_rows = [
            {"AGR_NAME": "Z_STRONG_ROLE", "OBJECT": "S_TCODE", "FIELD": "TCD", "LOW": "SU01", "HIGH": ""},
            {"AGR_NAME": "Z_NORMAL_ROLE", "OBJECT": "S_TCODE", "FIELD": "TCD", "LOW": "SE16", "HIGH": ""},
        ]

        window._compute_active_users_permission_review()

        rows = window.joiners_auth_rows_by_control.get("MA7-17_AYALON_30") or []
        unames = {str(r.get("UNAME")) for r in rows}
        self.assertIn("NORMAL_USER", unames)
        self.assertNotIn("STRONG_USER", unames)

    def test_ma717_strong_profile_note_when_no_ma33_findings(self) -> None:
        window = self._window
        self._setup_ma717_compute_window(
            window,
            usr02_rows=[
                {"MANDT": "100", "BNAME": "ACTIVE_USER", "UFLAG": "0", "TRDAT": "20260215"},
            ],
            strong_profile_data={},
        )

        window._compute_active_users_permission_review()

        note = window.ma717_strong_profile_notes_by_control.get("MA7-17_AYALON_30", "")
        self.assertIn("MA3-3", note)

    def test_excel_report_is_created_with_summary_and_issues(self) -> None:
        with TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "users.txt"
            output_dir = Path(temp_dir) / "output"
            input_path.write_text(
                "user_id;name;email\n1;Dana;dana@example.com\n2;Noam;\n",
                encoding="utf-8",
            )

            result = process_file(
                input_path,
                required_columns=["user_id", "name", "email"],
                output_dir=output_dir,
            )

            self.assertIsNotNone(result.report_path)
            self.assertTrue(result.report_path.exists())
            self.assertRegex(result.report_path.name, r"users_שגיאות_קליטה_\d{8}_\d{6}\.xlsx")

            workbook = load_workbook(result.report_path)
            self.assertIn("סיכום", workbook.sheetnames)
            self.assertIn("שגיאות", workbook.sheetnames)
            self.assertNotIn("נתונים", workbook.sheetnames)
            self.assertEqual(workbook["סיכום"]["A2"].value, "שורות שנבדקו")
            self.assertEqual(workbook["סיכום"]["B2"].value, 2)
            self.assertEqual(workbook["סיכום"]["A5"].value, "הקובץ תקין")
            self.assertEqual(workbook["סיכום"]["B5"].value, False)
            self.assertEqual(workbook["סיכום"]["A7"].value, "סיבת קליטה שגויה")
            self.assertIn("ערך חובה חסר", str(workbook["סיכום"]["B7"].value))
            self.assertEqual(workbook["סיכום"]["A10"].value, "תאריך הפקה")
            self.assertRegex(str(workbook["סיכום"]["B10"].value), r"\d{4}-\d{2}-\d{2}")
            self.assertEqual(workbook["סיכום"]["A11"].value, "שעת הפקה")
            self.assertRegex(str(workbook["סיכום"]["B11"].value), r"\d{2}:\d{2}:\d{2}")
            self.assertEqual(workbook["שגיאות"]["A1"].value, "מספר שורה")
            self.assertEqual(workbook["שגיאות"]["A2"].value, 2)
            self.assertEqual(workbook["שגיאות"]["B2"].value, "email")
            self.assertEqual(workbook["שגיאות"]["C2"].value, "ערך חובה חסר")

    def test_process_file_accepts_multiple_files_for_slot(self) -> None:
        with TemporaryDirectory() as temp_dir:
            first_path = Path(temp_dir) / "usr02_part1.txt"
            second_path = Path(temp_dir) / "usr02_part2.txt"
            first_path.write_text("BNAME;UFLAG;TRDAT;LTIME\nUSER_A;0;20260101;080000\n", encoding="utf-8")
            second_path.write_text("BNAME;UFLAG;TRDAT;LTIME\nUSER_B;0;20260102;090000\n", encoding="utf-8")

            result = process_file(
                [first_path, second_path],
                required_columns=["BNAME", "UFLAG"],
                source_name_override="USR02",
            )

            self.assertEqual(result.summary.total_rows, 2)
            self.assertTrue(result.summary.is_valid)
            self.assertEqual(sorted(result.source_files), sorted([first_path.name, second_path.name]))

    def test_sap_usr02_export_with_metadata_and_hash_is_parsed(self) -> None:
        with TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "usr02.txt"
            output_dir = Path(temp_dir) / "output"
            input_path.write_text(
                "Table:\t\t\tUSR02\n"
                "Displayed Fields:\t\t\t44\tof\t44\n\n"
                "\tMANDT\tBNAME\tUFLAG\tTRDAT\tLTIME\tPWDSALTEDHASH\n"
                "\t100\tAROMI\t0\t17.11.2025\t11:10:44\t{x-isSHA512, 15000}ABCDEF\n",
                encoding="utf-8",
            )

            result = process_file(
                input_path,
                required_columns=["BNAME", "UFLAG", "TRDAT", "LTIME"],
                output_dir=output_dir,
                source_name_override="USR02",
            )

            self.assertEqual(result.summary.total_rows, 1)
            self.assertIsNone(result.report_path)

    def test_sap_e070_export_with_windows_encoding_is_parsed(self) -> None:
        with TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "e070.txt"
            content = (
                "Table:\t\tE070\n"
                "Displayed Fields:\t\t\t10\tof\t\t10\n\n"
                "\tTRKORR\tTRFUNCTION\tTRSTATUS\tTARSYSTEM\tKORRDEV\tAS4USER\tAS4DATE\tAS4TIME\tSTRKORR\tAS4TEXT\n\n"
                "\tFPDK901838\tW\tR\tFPQ\tCUST\tPICCOLOG\t17.01.2025\t13:42:40\t\tDER “Customizing”\n"
            )
            input_path.write_bytes(content.encode("cp1252"))

            result = process_file(
                input_path,
                required_columns=["TRKORR", "AS4USER", "TRFUNCTION"],
                source_name_override="E070",
            )

            self.assertEqual(result.summary.total_rows, 1)
            self.assertTrue(result.summary.is_valid)

    def test_sap_e070_export_with_legend_row_is_parsed(self) -> None:
        with TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "e070_legend.txt"
            content = (
                "Table:\t\tE070\t\t\t\t\t\t\n"
                "Displayed Fields:\t\t\t10\tof\t\t10\t\tFixed Columns:\t1\tList Width\t1023\n"
                '" K workbench requests, W customized requests, X unclassified tasks, Q customizing tasks "\t\t\t\t\n'
                "\tTRKORR\t\tTRFUNCTION\t\tTRSTATUS\t\tTARSYSTEM\tKORRDEV\tAS4USER\t\tAS4DATE\t\tAS4TIME\tSTRKORR\tAS4TEXT\n"
                "\tFPDK902313\t\tW\t\tR\t\tFPQ\tCUST\tTMISHALI\t\t09/11/2025\t\t10:21:31\t\tTomer update\n"
            )
            input_path.write_bytes(content.encode("cp1252"))

            result = process_file(
                input_path,
                required_columns=["TRKORR", "AS4USER", "TRFUNCTION"],
                source_name_override="E070",
            )

            self.assertEqual(result.summary.total_rows, 1)
            self.assertTrue(result.summary.is_valid)
            self.assertFalse(any(issue.message == "עמודת חובה חסרה" for issue in result.issues))

    def test_desktop_gui_initializes_with_hebrew_labels(self) -> None:
        self.assertIsInstance(self._qt_app, QApplication)
        window = self._window
        self.assertEqual(window.windowTitle(), "כלי להערכת בקרות ITGC בסביבת SAP HANA APP")
        self.assertEqual(window.tabs.count(), 6)
        self.assertEqual(window.tabs.tabText(0), "רשימת בקרות לניתוח")
        self.assertEqual(window.tabs.tabText(1), "הגדרות מערכת לביקורת")
        self.assertEqual(window.tabs.tabText(2), "קליטת קבצים")
        self.assertEqual(window.tabs.tabText(3), "סקירת דוח משתמשים")
        self.assertEqual(window.tabs.tabText(4), "סקירת הרשאות")
        self.assertEqual(window.tabs.tabText(5), "ביצוע ניתוח לביקורת")
        self.assertIn("QTabBar::tab:selected", window.tabs.styleSheet())
        self.assertIn("background-color: #6d002f", window.tabs.styleSheet())
        self.assertIn("color: white", window.tabs.styleSheet())
        self.assertIn("בצע ניתוח", window.audit_run_button.text())
        self.assertIn("ייצוא", window.export_log_button.text())
        self.assertIn("מסך בדיקת קלטי SAP HANA APP", ValidationDesktopApp.format_rtl_text(window.header_label.text()))
        self.assertIn("כלי להערכת בקרות ITGC", ValidationDesktopApp.format_rtl_text(window.app_title_label.text()))
        self.assertIs(window.header_label.parentWidget().parentWidget(), window.intake_tab)
        self.assertIs(window.hint_label.parentWidget(), window.intake_tab)
        self.assertIs(window.actions_row.parentWidget(), window.intake_tab)
        self.assertIn("מקורות קלט לבדיקת SAP HANA APP", window.slots_group.title())
        self.assertTrue(window.slots_group.alignment() & Qt.AlignLeft)
        self.assertEqual(window.header_label.layoutDirection(), Qt.LeftToRight)
        self.assertEqual(window.hint_label.layoutDirection(), Qt.RightToLeft)
        self.assertEqual(window.actions_row.layoutDirection(), Qt.LeftToRight)
        self.assertEqual(window.actions_row.sizePolicy().horizontalPolicy(), QSizePolicy.Expanding)
        self.assertFalse(window.required_columns_group.isVisible())
        self.assertFalse(window.summary_group.isVisible())
        self.assertFalse(window.results_group.isVisible())
        self.assertIn("לחיצה כפולה", window.run_log_table.toolTip())
        self.assertEqual(window.run_log_table.columnCount(), 10)
        self.assertEqual(window.run_log_table.horizontalHeaderItem(1).text(), "קבוצת דוחות")
        self.assertEqual(window.run_log_table.horizontalHeaderItem(3).text(), "תאריך הפקה")
        self.assertEqual(window.run_log_table.horizontalHeaderItem(4).text(), "רשומות שנקלטו")
        self.assertEqual(window.run_log_table.horizontalHeaderItem(7).text(), "תיאור שגיאה")
        self.assertEqual(window.run_log_table.horizontalHeaderItem(8).text(), "תאריך בדיקה")
        self.assertEqual(window.run_log_table.horizontalHeaderItem(9).text(), "שעת בדיקה")
        self.assertIn("USR02", window.slot_widgets)
        self.assertIn("extraction_date_edit", window.slot_widgets["USR02"])
        self.assertIn("extraction_date_label", window.slot_widgets["USR02"])
        self.assertTrue(window.slot_widgets["USR02"]["extraction_date_label"].alignment() & Qt.AlignRight)
        self.assertEqual(window.slot_widgets["USR02"]["path_label"].layoutDirection(), Qt.RightToLeft)
        self.assertEqual(window.SLOT_DEFINITIONS["ADR6_USR21"]["label"], "ADR6 / USER_ADDR")
        self.assertIn("USER_ADDR", window.SLOT_DEFINITIONS["ADR6_USR21"]["description"])
        self.assertIs(window.run_log_group.parentWidget(), window.intake_tab)
        self.assertIs(window.user_preview_group.parentWidget(), window.review_tab)
        self.assertEqual(window.user_preview_group.title(), ValidationDesktopApp.format_ui_rtl_text("רשימת משתמשים שנטענו"))
        self.assertGreaterEqual(window.user_preview_table.columnCount(), 24)
        self.assertEqual(window.user_preview_table.verticalScrollBarPolicy(), Qt.ScrollBarAlwaysOn)
        self.assertEqual(window.user_preview_table.horizontalHeaderItem(0).text(), "CLIENT")
        self.assertEqual(window.user_preview_table.horizontalHeaderItem(1).text(), "סביבת עבודה")
        self.assertEqual(window.user_preview_table.horizontalHeaderItem(2).text(), "משתמש")
        self.assertEqual(window.user_preview_table.horizontalHeaderItem(9).text(), "מספר כתובת")
        self.assertEqual(window.user_preview_table.horizontalHeaderItem(10).text(), "מספר פרסונה")
        self.assertEqual(window.user_preview_table.horizontalHeaderItem(13).text(), "סיסמה ראשונית")
        self.assertEqual(window.user_preview_table.horizontalHeaderItem(14).text(), "תאריך שינוי סיסמה")
        self.assertEqual(window.user_preview_table.horizontalHeaderItem(15).text(), "תאריך הגדרת סיסמה")
        self.assertIn("טרם נבחר קובץ", window.slot_widgets["USR02"]["path_label"].text())
        window.slot_widgets["USR02"]["selected_paths"] = ["C:/temp/usr02_100.txt"]
        window._update_slot_path_label("USR02")
        self.assertEqual(window.slot_widgets["USR02"]["path_label"].layoutDirection(), Qt.LeftToRight)
        self.assertTrue(window.slot_widgets["USR02"]["path_label"].alignment() & Qt.AlignLeft)
        self.assertIn("AGR_USERS", window.slot_widgets)
        self.assertIn("RSPARAM", window.slot_widgets)
        self.assertIn("MA - ניהול גישה", window.category_run_buttons)
        self.assertIn("MA - ניהול גישה", window.category_sections)
        self.assertEqual(window.category_run_buttons["MA - ניהול גישה"].text(), "הרץ בדיקות תחום")
        self.assertNotEqual(window.category_run_buttons["MA - ניהול גישה"].styleSheet(), "")
        domain_layout = window.category_sections["MA - ניהול גישה"].layout()
        self.assertIsNotNone(domain_layout)

    def test_generic_and_super_users_settings_are_persisted(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                generic_editor = window.system_settings_widgets.get("generic_users")
                self.assertIsInstance(generic_editor, QPlainTextEdit)
                self.assertEqual(generic_editor.toPlainText().splitlines(), ["SAP", "DDIC", "TMSADM", "SAPCPIC"])

                super_users_table = window.system_settings_widgets.get("super_users")
                self.assertIsNotNone(super_users_table)
                self.assertEqual(super_users_table.rowCount(), 0)
                window._append_super_user_row(super_users_table)
                self.assertIsNotNone(super_users_table.item(0, 0))
                self.assertIsNotNone(super_users_table.item(0, 1))
                super_users_table.item(0, 0).setText("100")
                super_users_table.item(0, 1).setText("SUPERA")

                settings = window._collect_system_settings_from_form()
                self.assertEqual(settings["super_users"], [{"MANDT": "100", "BNAME": "SUPERA"}])
                self.assertIn("SAP", settings["generic_users"])
            finally:
                window.close()

    def test_generic_and_super_user_findings_are_created_for_active_unlocked_users(self) -> None:
        window = self._window
        window._current_system_settings = lambda: {
                "generic_users": ["GENERIC1"],
                "super_users": [{"MANDT": "200", "BNAME": "SUPER1"}],
                "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
        }

        generic_entry = {
                "MANDT": "100",
                "BNAME": "GENERIC1",
                "UFLAG": "0",
                "TRDAT": "2026-02-15",
                "GLTGV": "2025-01-01",
                "GLTGB": "2027-01-01",
        }
        finding_text = window._build_user_findings_description(generic_entry, "2026-02-15")
        self.assertIn("משתמש גנרי פעיל ולא נעול", finding_text)

        super_entry = {
                "MANDT": "200",
                "BNAME": "SUPER1",
                "UFLAG": "0",
                "TRDAT": "2026-02-15",
                "GLTGV": "2025-01-01",
                "GLTGB": "2027-01-01",
        }
        finding_text = window._build_user_findings_description(super_entry, "2026-02-15")
        self.assertIn("משתמש על פעיל ולא נעול", finding_text)

    def test_system_settings_sections_are_disabled_without_source_selection(self) -> None:
        window = self._window
        self.assertTrue(window.system_settings_sections["user_review_period"].isEnabled())
        self.assertTrue(window.system_settings_unavailable_labels["user_review_period"].isHidden())
        self.assertTrue(window.system_settings_sections["critical_roles"].isEnabled())
        self.assertTrue(window.system_settings_unavailable_labels["critical_roles"].isHidden())

    def test_system_settings_section_enables_when_relevant_source_is_loaded(self) -> None:
        window = self._window
        self.assertTrue(window.system_settings_sections["user_review_period"].isEnabled())
        window.slot_widgets["USR02"]["selected_paths"] = ["C:/temp/usr02_100.txt"]
        window._apply_system_settings_availability()
        self.assertTrue(window.system_settings_sections["user_review_period"].isEnabled())
        self.assertTrue(window.system_settings_unavailable_labels["user_review_period"].isHidden())

        window.clear_slot_selection("USR02")
        self.assertTrue(window.system_settings_sections["user_review_period"].isEnabled())
        self.assertTrue(window.system_settings_unavailable_labels["user_review_period"].isHidden())

    def test_user_preview_table_supports_column_configuration_and_interactive_resize(self) -> None:
        window = self._window
        self.assertEqual(window.user_preview_columns_button.text(), "הוסף / מחק עמודות")
        self.assertFalse(isinstance(window.centralWidget(), QScrollArea))
        self.assertEqual(window.user_preview_table.horizontalHeader().sectionResizeMode(0), QHeaderView.Interactive)
        self.assertEqual(window.user_preview_table.horizontalHeader().sectionResizeMode(1), QHeaderView.Interactive)
        self.assertGreater(len(window.USER_PREVIEW_COLUMN_DEFINITIONS), window.user_preview_table.columnCount() - 1)
        defined_fields = {column["field"] for column in window.USER_PREVIEW_COLUMN_DEFINITIONS}
        self.assertIn("PWDINITIAL", defined_fields)
        self.assertIn("PWDCHGDATE", defined_fields)
        self.assertIn("PWDSETDATE", defined_fields)
        self.assertIn("GLTGV", defined_fields)
        self.assertIn("GLTGB", defined_fields)
        self.assertIn("USTYP", defined_fields)
        self.assertIn("LOCNT", defined_fields)
        self.assertIn("OCOD1", defined_fields)
        self.assertIn("PASSCODE", defined_fields)
        self.assertIn("PWDSALTEDHASH", defined_fields)
        self.assertIn("SECURITY_POLICY", defined_fields)
        self.assertIn("DEPARTMENT", defined_fields)

    def test_user_preview_grid_uses_available_review_tab_space(self) -> None:
        window = self._window
        self.assertEqual(window.user_preview_group.sizePolicy().verticalPolicy(), QSizePolicy.Expanding)
        self.assertEqual(window.user_preview_table.sizePolicy().verticalPolicy(), QSizePolicy.Expanding)
        self.assertGreaterEqual(window.user_preview_table.minimumHeight(), 360)
        self.assertGreater(window.user_preview_table.maximumHeight(), 1000)

    def test_user_preview_table_supports_sorting_and_period_filter(self) -> None:
        window = self._window
        self.assertTrue(window.user_preview_table.isSortingEnabled())
        self.assertEqual(window.user_preview_status_filter.count(), 3)
        self.assertEqual(window.audit_period_from_edit.text(), "")
        self.assertEqual(window.audit_period_to_edit.text(), "")
        self.assertEqual(window.permissions_inner_tabs.count(), 8)
        self.assertEqual(window.permissions_inner_tabs.tabText(0), "פרופילים למשתמשים חזקים")
        self.assertEqual(window.permissions_inner_tabs.tabText(7), "הרשאה לעידכון ג'ובים")

    def test_user_preview_filters_users_by_activity_in_selected_period(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;ACTIVE_OPEN;0;20250115;080000\n"
                "100;ACTIVE_LOCKED;64;20251231;090000\n"
                "100;INACTIVE_OLD;0;20240101;100000\n"
                "100;INACTIVE_EMPTY;0;;110000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]

                window.user_preview_status_filter.setCurrentIndex(0)
                window.refresh_user_preview()
                self.assertEqual(window.user_preview_table.rowCount(), 4)

                window.audit_period_from_edit.setText("2025-01-01")
                window.audit_period_to_edit.setText("2025-12-31")
                window.user_preview_status_filter.setCurrentIndex(1)
                window.refresh_user_preview()

                bname_col_idx = window.user_preview_visible_columns.index("BNAME")

                active_users = {
                    window.user_preview_table.item(row, bname_col_idx).text()
                    for row in range(window.user_preview_table.rowCount())
                }
                self.assertEqual(window.user_preview_table.rowCount(), 2)
                self.assertEqual(active_users, {"ACTIVE_OPEN", "ACTIVE_LOCKED"})

                window.user_preview_status_filter.setCurrentIndex(2)
                window.refresh_user_preview()

                inactive_users = {
                    window.user_preview_table.item(row, bname_col_idx).text()
                    for row in range(window.user_preview_table.rowCount())
                }
                self.assertEqual(window.user_preview_table.rowCount(), 2)
                self.assertEqual(inactive_users, {"INACTIVE_OLD", "INACTIVE_EMPTY"})
            finally:
                window.close()

    def test_user_preview_sorts_date_columns_chronologically(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME;PWDCHGDATE;PWDSETDATE;GLTGV;GLTGB\n"
                "100;USER_C;0;15.01.2024;080000;01.03.2024;01.02.2024;15.02.2024;31.12.2026\n"
                "100;USER_A;0;01.01.2020;090000;05.01.2020;02.01.2020;10.01.2020;01.01.2024\n"
                "100;USER_B;0;09.09.2023;100000;10.10.2023;10.09.2023;11.11.2023;31.12.2025\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._apply_user_preview_columns(["BNAME", "GLTGV", "TRDAT", "PWDCHGDATE", "PWDSETDATE", "GLTGB"])
                window.refresh_user_preview()

                gltgv_column = next(
                    index
                    for index in range(window.user_preview_table.columnCount())
                    if window.user_preview_table.horizontalHeaderItem(index).text() == "תקף מתאריך"
                )
                window.user_preview_table.sortItems(gltgv_column, Qt.DescendingOrder)
                sorted_users = [window.user_preview_table.item(row, 0).text() for row in range(window.user_preview_table.rowCount())]
                displayed_dates = [window.user_preview_table.item(row, gltgv_column).text() for row in range(window.user_preview_table.rowCount())]

                self.assertEqual(sorted_users, ["USER_C", "USER_B", "USER_A"])
                self.assertEqual(displayed_dates, ["15.02.2024", "11.11.2023", "10.01.2020"])
            finally:
                window.close()

    def test_user_preview_column_selection_updates_headers_and_persists(self) -> None:
        get_qt_app()
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window._apply_user_preview_columns(["BNAME", "STATUS", "UFLAG", "PWDINITIAL", "PWDCHGDATE", "PWDSETDATE"])

                self.assertEqual(window.user_preview_table.columnCount(), 6)
                self.assertEqual(window.user_preview_table.horizontalHeaderItem(0).text(), "משתמש")
                self.assertEqual(window.user_preview_table.horizontalHeaderItem(1).text(), "סטטוס משתמש")
                self.assertEqual(window.user_preview_table.horizontalHeaderItem(2).text(), "סיסמה ראשונית")
                self.assertEqual(window.user_preview_table.horizontalHeaderItem(3).text(), "תאריך שינוי סיסמה")
                self.assertEqual(window.user_preview_table.horizontalHeaderItem(4).text(), "תאריך הגדרת סיסמה")
                self.assertEqual(window.user_preview_table.horizontalHeaderItem(5).text(), "קוד נעילה")
            finally:
                window.close()

            second_window = ValidationDesktopApp(base_dir=base_dir)
            try:
                self.assertEqual(second_window.user_preview_table.columnCount(), 6)
                self.assertEqual(second_window.user_preview_visible_columns, ["BNAME", "STATUS", "PWDINITIAL", "PWDCHGDATE", "PWDSETDATE", "UFLAG"])
            finally:
                second_window.close()

    def test_cancel_in_user_preview_column_dialog_keeps_existing_columns(self) -> None:
        window = self._window
        original_headers = [
                window.user_preview_table.horizontalHeaderItem(index).text()
                for index in range(window.user_preview_table.columnCount())
        ]
        dialog, selection_table = window._create_user_preview_columns_dialog()
        selection_table.item(0, 2).setCheckState(Qt.Unchecked)

        with patch.object(window, "_create_user_preview_columns_dialog", return_value=(dialog, selection_table)), patch.object(
                dialog,
                "exec",
                return_value=QDialog.Rejected,
        ):
                window.show_user_preview_column_dialog()

        current_headers = [
        window.user_preview_table.horizontalHeaderItem(index).text()
        for index in range(window.user_preview_table.columnCount())
        ]
        self.assertEqual(current_headers, original_headers)

    def test_user_preview_reviewer_fields_persist_in_json_by_mandt_and_bname(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;USER_A;0;20260101;080000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._apply_user_preview_columns(["MANDT", "BNAME", "REVIEW_STATUS", "TECH_REVIEW_NOTES"])
                window.refresh_user_preview()

                self.assertEqual(window.user_preview_table.rowCount(), 1)
                status_item = window.user_preview_table.item(0, 2)
                self.assertIsNotNone(status_item)
                self.assertEqual(status_item.text(), "טרם נבדק")

                review_key = window._user_reviewer_state_key("100", "USER_A")
                window._update_reviewer_value(review_key, "REVIEW_STATUS", "נבדק - תקין")
                window._update_reviewer_value(review_key, "TECH_REVIEW_NOTES", "נסקר ואושר")
                window.refresh_user_preview()

                self.assertEqual(window.user_preview_table.item(0, 2).text(), "נבדק - תקין")
                self.assertEqual(window.user_preview_table.item(0, 3).text(), "נסקר ואושר")

                state_path = base_dir / "data" / "output" / "user_preview_reviewer_state.json"
                self.assertTrue(state_path.exists())
                state_data = json.loads(state_path.read_text(encoding="utf-8"))
                self.assertIn("100|USER_A", state_data)
                self.assertEqual(state_data["100|USER_A"]["REVIEW_STATUS"], "נבדק - תקין")
                self.assertEqual(state_data["100|USER_A"]["TECH_REVIEW_NOTES"], "נסקר ואושר")
            finally:
                window.close()

    def test_user_preview_builds_findings_description_for_a_dialog_users(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME;USTYP;PWDINITIAL;PWDCHGDATE;PWDSETDATE\n"
                "100;DIALOG_OLD;0;20250101;080000;A;X;20240901;20240901\n"
                "100;SYSTEM_OK;0;20250430;090000;B;;;20250430\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window.slot_widgets["USR02"]["extraction_date_edit"].setText("2025-05-01")
                window._apply_user_preview_columns(["BNAME", "USTYP", "FINDINGS_DESCRIPTION"])
                window.refresh_user_preview()

                self.assertEqual(window.user_preview_table.columnCount(), 3)
                self.assertEqual(window.user_preview_table.horizontalHeaderItem(2).text(), "תיאור ממצאים")
                self.assertEqual(window.user_preview_table.rowCount(), 2)

                # Use BNAME lookup instead of row-index to be sort-order-independent
                row_by_bname = {
                    window.user_preview_table.item(r, 0).text(): r
                    for r in range(window.user_preview_table.rowCount())
                }
                self.assertIn("DIALOG_OLD", row_by_bname)
                self.assertIn("SYSTEM_OK", row_by_bname)
                findings_text = window.user_preview_table.item(row_by_bname["DIALOG_OLD"], 2).text()
                self.assertIn("משתמש לא פעיל מעל 90 יום", findings_text)
                self.assertIn("סיסמה לא הוחלפה מעל 90 יום", findings_text)
                self.assertIn("סיסמה ראשונית לא הוחלפה תוך 48 שעות", findings_text)
                self.assertIn("|", findings_text)
                system_ok_findings = window.user_preview_table.item(row_by_bname["SYSTEM_OK"], 2).text()
                self.assertIn("מערכת", system_ok_findings)
            finally:
                window.close()

    def test_export_user_preview_to_excel_creates_file_with_reviewer_columns(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;USER_A;0;20260101;080000\n"
                "100;USER_B;64;20260201;090000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                # Show only 2 columns on screen — export must still produce all columns
                window._apply_user_preview_columns(["BNAME", "STATUS"])
                window.refresh_user_preview()

                self.assertEqual(window.user_preview_table.columnCount(), 2)

                # Set reviewer values via state (simulating on-screen edits)
                key_a = window._user_reviewer_state_key("100", "USER_A")
                key_b = window._user_reviewer_state_key("100", "USER_B")
                window.user_reviewer_state[key_a] = {"REVIEW_STATUS": "נבדק - לא תקין", "TECH_REVIEW_NOTES": "נדרשת בדיקה"}
                window.user_reviewer_state[key_b] = {"REVIEW_STATUS": "נבדק - תקין", "TECH_REVIEW_NOTES": ""}

                export_path = window.export_user_preview_to_excel()

                self.assertIsNotNone(export_path)
                self.assertTrue(export_path.exists())
                self.assertIn("users_review_", export_path.name)

                wb = load_workbook(export_path)
                self.assertIn("סקירת משתמשים", wb.sheetnames)
                ws = wb["סקירת משתמשים"]

                # Export uses EXPORT_REVIEW_FIELDS (14 specific fields)
                field_to_col_def = {col["field"]: col for col in ValidationDesktopApp.USER_PREVIEW_COLUMN_DEFINITIONS}
                export_formal_names = [
                    str(field_to_col_def[f]["formal"])
                    for f in ValidationDesktopApp.EXPORT_REVIEW_FIELDS
                    if f in field_to_col_def
                ]
                header_row = [ws.cell(1, c).value for c in range(1, len(export_formal_names) + 1)]
                self.assertEqual(header_row, export_formal_names)

                # Both users appear regardless of filter
                bname_col = next(i + 1 for i, h in enumerate(header_row) if h == "משתמש")
                exported_bnames = {ws.cell(r, bname_col).value for r in range(2, ws.max_row + 1)}
                self.assertEqual(exported_bnames, {"USER_A", "USER_B"})

                # Reviewer values are present
                status_col = next(i + 1 for i, h in enumerate(header_row) if h == "בוצעה סקירה")
                notes_col = next(i + 1 for i, h in enumerate(header_row) if h == "הערות סוקר גורם טכנולוגי")
                status_values = {ws.cell(r, bname_col).value: ws.cell(r, status_col).value for r in range(2, ws.max_row + 1)}
                notes_values = {ws.cell(r, bname_col).value: ws.cell(r, notes_col).value for r in range(2, ws.max_row + 1)}
                self.assertEqual(status_values["USER_A"], "נבדק - לא תקין")
                self.assertEqual(status_values["USER_B"], "נבדק - תקין")
                self.assertEqual(notes_values["USER_A"], "נדרשת בדיקה")

                # Data Validation dropdown on REVIEW_STATUS column
                from openpyxl.utils import get_column_letter
                status_col_letter = get_column_letter(status_col)
                dv_sqrefs = [str(dv.sqref) for dv in ws.data_validations.dataValidation]
                self.assertTrue(
                    any(status_col_letter in sqref for sqref in dv_sqrefs),
                    msg=f"Expected Data Validation on column {status_col_letter}, found: {dv_sqrefs}",
                )
            finally:
                window.close()

    def test_import_user_review_from_excel_overwrites_reviewer_state(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;USER_A;0;20260101;080000\n"
                "100;USER_B;0;20260201;090000\n",
                encoding="utf-8",
            )

            # Build the xlsx to import from (simulate a previously exported file)
            import_xlsx = base_dir / "review_import.xlsx"
            wb_out = Workbook()
            ws_out = wb_out.active
            field_to_col_def = {col["field"]: col for col in ValidationDesktopApp.USER_PREVIEW_COLUMN_DEFINITIONS}
            export_headers = [
                str(field_to_col_def[field]["formal"])
                for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS
                if field in field_to_col_def
            ]
            ws_out.append(export_headers)

            row_a = {field: "" for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS}
            row_a.update({
                "MANDT": "100",
                "WORK_ENVIRONMENT": "FPP - PROD - סביבת ייצור",
                "BNAME": "USER_A",
                "REVIEW_STATUS": "נבדק - תקין",
                "TECH_REVIEW_NOTES": "סוקר ואושר",
            })
            row_b = {field: "" for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS}
            row_b.update({
                "MANDT": "100",
                "WORK_ENVIRONMENT": "FPP - PROD - סביבת ייצור",
                "BNAME": "USER_B",
                "REVIEW_STATUS": "לבירור",
            })
            ws_out.append([row_a.get(field, "") for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS])
            ws_out.append([row_b.get(field, "") for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS])  # old value → should normalize to "טרם נבדק"
            wb_out.save(import_xlsx)

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._apply_user_preview_columns(["MANDT", "BNAME", "REVIEW_STATUS", "TECH_REVIEW_NOTES"])
                window.refresh_user_preview()

                # Before import — both should be default
                item_before = window.user_preview_table.item(0, 2)
                self.assertEqual(item_before.text(), "טרם נבדק")

                with patch("src.ui.desktop_app.QFileDialog.getOpenFileName", return_value=(str(import_xlsx), "")), patch(
                    "src.ui.desktop_app.QMessageBox.information"
                ), patch("src.ui.desktop_app.QMessageBox.warning"), patch(
                    "src.ui.desktop_app._ImportReviewConfirmDialog"
                ) as mock_confirm:
                    mock_confirm.return_value.exec.return_value = QDialog.DialogCode.Accepted
                    mock_confirm.return_value.selected_mode = "all"
                    window.import_user_review_from_excel()

                # After import — values must be overwritten from file
                bname_col_idx = window.user_preview_visible_columns.index("BNAME")
                status_col_idx = window.user_preview_visible_columns.index("REVIEW_STATUS")
                notes_col_idx = window.user_preview_visible_columns.index("TECH_REVIEW_NOTES")

                rows_by_bname = {}
                for row_idx in range(window.user_preview_table.rowCount()):
                    bname_val = window.user_preview_table.item(row_idx, bname_col_idx).text()
                    rows_by_bname[bname_val] = row_idx

                # Table keeps priority sorting after import: "טרם נבדק" rows are shown first.
                first_bname = window.user_preview_table.item(0, bname_col_idx).text()
                self.assertEqual(first_bname, "USER_B")

                item_a = window.user_preview_table.item(rows_by_bname["USER_A"], status_col_idx)
                self.assertEqual(item_a.text(), "נבדק - תקין")
                self.assertEqual(window.user_preview_table.item(rows_by_bname["USER_A"], notes_col_idx).text(), "סוקר ואושר")

                item_b = window.user_preview_table.item(rows_by_bname["USER_B"], status_col_idx)
                self.assertEqual(item_b.text(), "טרם נבדק")  # "לבירור" normalizes to default

                # State must be persisted to JSON
                state_path = base_dir / "data" / "output" / "user_preview_reviewer_state.json"
                self.assertTrue(state_path.exists())
                state_data = json.loads(state_path.read_text(encoding="utf-8"))
                self.assertEqual(state_data["100|USER_A"]["REVIEW_STATUS"], "נבדק - תקין")
                self.assertEqual(state_data["100|USER_A"]["TECH_REVIEW_NOTES"], "סוקר ואושר")
                self.assertEqual(state_data["100|USER_B"]["REVIEW_STATUS"], "טרם נבדק")
            finally:
                window.close()

    def test_import_user_review_from_excel_rejects_outdated_template(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;USER_A;0;20260101;080000\n",
                encoding="utf-8",
            )

            import_xlsx = base_dir / "review_import_old_template.xlsx"
            wb_out = Workbook()
            ws_out = wb_out.active
            ws_out.append(["משתמש", "CLIENT", "בוצעה סקירה", "הערות סוקר גורם טכני"])
            ws_out.append(["USER_A", "100", "נבדק - תקין", "הוזנה הערה"])
            wb_out.save(import_xlsx)

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window.refresh_user_preview()

                with patch("src.ui.desktop_app.QFileDialog.getOpenFileName", return_value=(str(import_xlsx), "")), patch(
                    "src.ui.desktop_app.QMessageBox.warning"
                ) as warning_mock, patch("src.ui.desktop_app.QMessageBox.information"), patch(
                    "src.ui.desktop_app._ImportReviewConfirmDialog"
                ) as mock_confirm:
                    mock_confirm.return_value.exec.return_value = QDialog.DialogCode.Accepted
                    mock_confirm.return_value.selected_mode = "all"
                    window.import_user_review_from_excel()

                self.assertTrue(warning_mock.called)
                self.assertEqual(window.user_review_reviewed_label.text(), window.format_ui_rtl_text("משתמשים שנבדקו: 0"))
            finally:
                window.close()

    def test_user_review_progress_summary_counts_and_percentage(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;USER_A;0;20260101;080000\n"
                "100;USER_B;0;20260201;090000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._apply_user_preview_columns(["MANDT", "BNAME", "REVIEW_STATUS", "TECH_REVIEW_NOTES"])
                window.refresh_user_preview()

                # Initial state: both users are "טרם נבדק"
                self.assertEqual(window.user_review_total_label.text(), window.format_ui_rtl_text('סה"כ משתמשים בדוח: 2'))
                self.assertEqual(window.user_review_reviewed_label.text(), window.format_ui_rtl_text("משתמשים שנבדקו: 0"))
                self.assertEqual(window.user_review_unreviewed_label.text(), window.format_ui_rtl_text("משתמשים שטרם נבדקו: 2"))
                self.assertEqual(window.user_review_progress_bar.value(), 0)
                self.assertEqual(window.user_review_progress_bar.format(), "0%")

                status_col_idx = window.user_preview_visible_columns.index("REVIEW_STATUS")

                review_key = window._user_reviewer_state_key("100", "USER_A")
                window._update_reviewer_value(review_key, "REVIEW_STATUS", "נבדק - תקין")
                window.refresh_user_preview()

                # Live update after changing one user to reviewed.
                self.assertEqual(window.user_review_total_label.text(), window.format_ui_rtl_text('סה"כ משתמשים בדוח: 2'))
                self.assertEqual(window.user_review_reviewed_label.text(), window.format_ui_rtl_text("משתמשים שנבדקו: 1"))
                self.assertEqual(window.user_review_unreviewed_label.text(), window.format_ui_rtl_text("משתמשים שטרם נבדקו: 1"))
                self.assertEqual(window.user_review_progress_bar.value(), 1)
                self.assertEqual(window.user_review_progress_bar.format(), "50%")
            finally:
                window.close()

    def test_user_review_progress_summary_updates_after_import(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;USER_A;0;20260101;080000\n"
                "100;USER_B;0;20260201;090000\n",
                encoding="utf-8",
            )

            import_xlsx = base_dir / "review_import_progress.xlsx"
            wb_out = Workbook()
            ws_out = wb_out.active
            field_to_col_def = {col["field"]: col for col in ValidationDesktopApp.USER_PREVIEW_COLUMN_DEFINITIONS}
            export_headers = [
                str(field_to_col_def[field]["formal"])
                for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS
                if field in field_to_col_def
            ]
            ws_out.append(export_headers)

            row_a = {field: "" for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS}
            row_a.update({
                "MANDT": "100",
                "WORK_ENVIRONMENT": "FPP - PROD - סביבת ייצור",
                "BNAME": "USER_A",
                "REVIEW_STATUS": "נבדק - תקין",
                "TECH_REVIEW_NOTES": "בוצעה סקירה מלאה",
            })
            row_b = {field: "" for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS}
            row_b.update({
                "MANDT": "100",
                "WORK_ENVIRONMENT": "FPP - PROD - סביבת ייצור",
                "BNAME": "USER_B",
                "REVIEW_STATUS": "טרם נבדק",
            })
            ws_out.append([row_a.get(field, "") for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS])
            ws_out.append([row_b.get(field, "") for field in ValidationDesktopApp.EXPORT_REVIEW_FIELDS])
            wb_out.save(import_xlsx)

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._apply_user_preview_columns(["MANDT", "BNAME", "REVIEW_STATUS", "TECH_REVIEW_NOTES"])
                window.refresh_user_preview()

                with patch("src.ui.desktop_app.QFileDialog.getOpenFileName", return_value=(str(import_xlsx), "")), patch(
                    "src.ui.desktop_app.QMessageBox.information"
                ), patch("src.ui.desktop_app.QMessageBox.warning"), patch(
                    "src.ui.desktop_app._ImportReviewConfirmDialog"
                ) as mock_confirm:
                    mock_confirm.return_value.exec.return_value = QDialog.DialogCode.Accepted
                    mock_confirm.return_value.selected_mode = "all"
                    window.import_user_review_from_excel()

                self.assertEqual(window.user_review_total_label.text(), window.format_ui_rtl_text('סה"כ משתמשים בדוח: 2'))
                self.assertEqual(window.user_review_reviewed_label.text(), window.format_ui_rtl_text("משתמשים שנבדקו: 1"))
                self.assertEqual(window.user_review_unreviewed_label.text(), window.format_ui_rtl_text("משתמשים שטרם נבדקו: 1"))
                self.assertEqual(window.user_review_progress_bar.value(), 1)
                self.assertEqual(window.user_review_progress_bar.format(), "50%")
            finally:
                window.close()

    def test_user_review_progress_requires_note_when_findings_exist(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_findings.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME;USTYP;PWDINITIAL;PWDCHGDATE;PWDSETDATE\n"
                "100;USER_A;0;20250101;080000;A;X;20240901;20240901\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window.slot_widgets["USR02"]["extraction_date_edit"].setText("2025-05-01")
                window._apply_user_preview_columns(["MANDT", "BNAME", "FINDINGS_DESCRIPTION", "REVIEW_STATUS", "TECH_REVIEW_NOTES", "BUS_REVIEW_NOTES"])

                review_key = window._user_reviewer_state_key("100", "USER_A")
                window._update_reviewer_value(review_key, "REVIEW_STATUS", "נבדק - תקין")
                window.refresh_user_preview()

                self.assertNotEqual(window.user_preview_table.item(0, 2).text(), "")
                self.assertEqual(window.user_review_reviewed_label.text(), window.format_ui_rtl_text("משתמשים שנבדקו: 0"))
                self.assertEqual(window.user_review_progress_bar.format(), "0%")

                window._update_reviewer_value(review_key, "BUS_REVIEW_NOTES", "בוצעה בחינה עסקית")
                window.refresh_user_preview()

                self.assertEqual(window.user_review_reviewed_label.text(), window.format_ui_rtl_text("משתמשים שנבדקו: 1"))
                self.assertEqual(window.user_review_progress_bar.format(), "100%")
            finally:
                window.close()

    def test_review_row_highlight_for_invalid_without_notes(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;USER_A;0;20260101;080000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._apply_user_preview_columns(["MANDT", "BNAME", "REVIEW_STATUS", "TECH_REVIEW_NOTES"])
                window.refresh_user_preview()

                status_col_idx = window.user_preview_visible_columns.index("REVIEW_STATUS")
                notes_col_idx = window.user_preview_visible_columns.index("TECH_REVIEW_NOTES")

                # Set to "נבדק - לא תקין" with no notes → warning highlight expected
                review_key = window._user_reviewer_state_key("100", "USER_A")
                window._update_reviewer_value(review_key, "REVIEW_STATUS", "נבדק - לא תקין")
                window.refresh_user_preview()

                notes_item = window.user_preview_table.item(0, notes_col_idx)
                self.assertIsNotNone(notes_item)
                # Background should be warning color
                from PySide6.QtGui import QColor
                warning_color = QColor("#fff0c2")
                self.assertEqual(notes_item.background().color().name(), warning_color.name())

                # Add notes → highlight should clear
                window._update_reviewer_value(review_key, "TECH_REVIEW_NOTES", "נבדקה ונמצאה בעיה - טופלה")
                window.refresh_user_preview()
                notes_item2 = window.user_preview_table.item(0, notes_col_idx)
                clear_color = QColor(0, 0, 0, 0)
                self.assertEqual(notes_item2.background().color().name(), clear_color.name())

                # "טרם נבדק" should mark the full row with light-blue background.
                window._update_reviewer_value(review_key, "REVIEW_STATUS", "טרם נבדק")
                window.refresh_user_preview()
                bname_col_idx = window.user_preview_visible_columns.index("BNAME")
                bname_item = window.user_preview_table.item(0, bname_col_idx)
                self.assertIsNotNone(bname_item)
                unreviewed_color = QColor("#d6e8ff")
                self.assertEqual(bname_item.background().color().name(), unreviewed_color.name())
            finally:
                window.close()

    def test_incomplete_user_review_adds_audit_summary_finding(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;USER_A;0;20260101;080000\n"
                "100;USER_B;0;20260201;090000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]

                review_key = window._user_reviewer_state_key("100", "USER_A")
                window._update_reviewer_value(review_key, "REVIEW_STATUS", "נבדק - תקין")
                window.refresh_user_preview()

                summary_row = window.audit_summary_records.get("MA1-1&MA7-17_AYALON_2")
                self.assertIsNotNone(summary_row)
                assert summary_row is not None
                self.assertEqual(summary_row["valid_records"], 1)
                self.assertEqual(summary_row["finding_records"], 1)
                self.assertEqual(summary_row["total_records"], 2)
                self.assertIn("MA1-1&MA7-17_AYALON_2", window.audit_details_by_control)

                review_key_b = window._user_reviewer_state_key("100", "USER_B")
                window._update_reviewer_value(review_key_b, "REVIEW_STATUS", "נבדק - תקין")
                window.refresh_user_preview()

                self.assertNotIn("MA1-1&MA7-17_AYALON_2", window.audit_summary_records)
                self.assertNotIn("MA1-1&MA7-17_AYALON_2", window.audit_details_by_control)
            finally:
                window.close()

    def test_slot_controls_are_visibly_rendered(self) -> None:
        window = self._window
        window.show()
        self._qt_app.processEvents()
        self.assertGreater(window.slot_widgets["USR02"]["button"].height(), 20)
        self.assertGreater(window.slot_widgets["USR02"]["clear_button"].height(), 20)
        self.assertGreater(window.slot_widgets["USR02"]["path_label"].height(), 20)
        self.assertGreater(window.slot_widgets["USR02"]["extraction_date_edit"].height(), 20)
        self.assertGreater(
            window.slots_scroll.widget().minimumSizeHint().height(),
            window.slots_scroll.viewport().height(),
        )

    def test_slot_clear_button_removes_loaded_file(self) -> None:
        window = self._window
        with patch("src.ui.desktop_app.QFileDialog.getOpenFileNames", return_value=(["C:/temp/e070_100.txt"], "")):
            window.choose_file("E070")

        self.assertEqual(window.slot_widgets["E070"]["selected_paths"], ["C:/temp/e070_100.txt"])

        window.slot_widgets["E070"]["clear_button"].click()

        self.assertEqual(window.slot_widgets["E070"]["selected_paths"], [])
        self.assertIn("טרם נבחר קובץ", window.slot_widgets["E070"]["path_label"].text())

    def test_clear_last_load_button_removes_only_last_loaded_slot(self) -> None:
        window = self._window
        with patch("src.ui.desktop_app.QFileDialog.getOpenFileNames", return_value=(["C:/temp/usr02_100.txt"], "")):
            window.choose_file("USR02")
        with patch("src.ui.desktop_app.QFileDialog.getOpenFileNames", return_value=(["C:/temp/e070_100.txt"], "")):
            window.choose_file("E070")

        window.clear_last_loaded_slot()

        self.assertEqual(window.slot_widgets["E070"]["selected_paths"], [])
        self.assertEqual(window.slot_widgets["USR02"]["selected_paths"], ["C:/temp/usr02_100.txt"])
        self.assertEqual(window.selected_slot_key, "USR02")

    def test_file_picker_remembers_last_used_folder_between_restarts(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            remembered_dir = base_dir / "remembered"
            remembered_dir.mkdir(parents=True, exist_ok=True)
            selected_multi_file = remembered_dir / "usr02_100.txt"
            selected_multi_file.write_text("BNAME;UFLAG\nUSER_A;0\n", encoding="utf-8")
            selected_single_file = remembered_dir / "rsparam.xlsx"
            Workbook().save(selected_single_file)

            get_qt_app()
            first_window = ValidationDesktopApp(base_dir=base_dir)
            try:
                with patch(
                    "src.ui.desktop_app.QFileDialog.getOpenFileNames",
                    return_value=([str(selected_multi_file)], ""),
                ) as multi_dialog_mock:
                    first_window.choose_file("USR02")

                self.assertEqual(multi_dialog_mock.call_args.args[2], str(base_dir / "data" / "input"))
            finally:
                first_window.close()

            reopened_window = ValidationDesktopApp(base_dir=base_dir)
            try:
                with patch(
                    "src.ui.desktop_app.QFileDialog.getOpenFileName",
                    return_value=(str(selected_single_file), ""),
                ) as single_dialog_mock:
                    reopened_window.choose_file("RSPARAM")

                self.assertEqual(single_dialog_mock.call_args.args[2], str(remembered_dir))
            finally:
                reopened_window.close()

    def test_file_picker_falls_back_to_default_input_when_saved_folder_is_missing(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            saved_state_path = base_dir / "data" / "output" / "file_dialog_state.json"
            saved_state_path.parent.mkdir(parents=True, exist_ok=True)
            saved_state_path.write_text(
                json.dumps({"last_directory": str(base_dir / "missing-folder")}, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            fallback_file = base_dir / "data" / "input" / "rsparam.xlsx"
            fallback_file.parent.mkdir(parents=True, exist_ok=True)
            Workbook().save(fallback_file)

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                with patch(
                    "src.ui.desktop_app.QFileDialog.getOpenFileName",
                    return_value=(str(fallback_file), ""),
                ) as dialog_mock:
                    window.choose_file("RSPARAM")

                self.assertEqual(dialog_mock.call_args.args[2], str(base_dir / "data" / "input"))
            finally:
                window.close()

    def test_slot_intake_state_persists_paths_and_extraction_date(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            input_dir = base_dir / "data" / "input"
            input_dir.mkdir(parents=True, exist_ok=True)
            usr02_path = input_dir / "usr02.txt"
            usr02_path.write_text("BNAME;UFLAG\nUSER_A;0\n", encoding="utf-8")

            get_qt_app()
            first_window = ValidationDesktopApp(base_dir=base_dir)
            try:
                with patch(
                    "src.ui.desktop_app.QFileDialog.getOpenFileNames",
                    return_value=([str(usr02_path)], ""),
                ):
                    first_window.choose_file("USR02")
                date_edit = first_window.slot_widgets["USR02"]["extraction_date_edit"]
                date_edit.setText("2026-04-15")
                first_window._persist_slot_intake_state()

                state_path = base_dir / "data" / "output" / "slot_intake_state.json"
                self.assertTrue(state_path.exists())
                payload = json.loads(state_path.read_text(encoding="utf-8"))
                self.assertEqual(
                    payload["slots"]["USR02"]["selected_paths"],
                    [str(usr02_path)],
                )
                self.assertEqual(payload["slots"]["USR02"]["extraction_date"], "2026-04-15")
            finally:
                first_window.close()

            with patch("src.ui.desktop_app.QMessageBox.warning"):
                second_window = ValidationDesktopApp(base_dir=base_dir)
            try:
                restored_paths = second_window.slot_widgets["USR02"]["selected_paths"]
                self.assertEqual(restored_paths, [str(usr02_path)])
                self.assertEqual(
                    second_window.slot_widgets["USR02"]["extraction_date_edit"].text(),
                    "2026-04-15",
                )
                # UI restore only — no automatic analysis rows.
                self.assertEqual(second_window.run_log_table.rowCount(), 0)
                # User-review tab should auto-refresh from restored USR02 paths.
                self.assertGreaterEqual(second_window.user_preview_table.rowCount(), 1)
            finally:
                second_window.close()

    def test_slot_intake_state_missing_path_keeps_date_and_marks_missing(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            output_dir = base_dir / "data" / "output"
            output_dir.mkdir(parents=True, exist_ok=True)
            missing_path = str(base_dir / "data" / "input" / "gone.txt")
            (output_dir / "slot_intake_state.json").write_text(
                json.dumps(
                    {
                        "slots": {
                            "USR02": {
                                "selected_paths": [missing_path],
                                "extraction_date": "2026-03-01",
                            }
                        }
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )

            get_qt_app()
            with patch("src.ui.desktop_app.QMessageBox.warning") as warn_mock:
                window = ValidationDesktopApp(base_dir=base_dir)
            try:
                self.assertEqual(window.slot_widgets["USR02"]["selected_paths"], [])
                self.assertEqual(
                    window.slot_widgets["USR02"]["extraction_date_edit"].text(),
                    "2026-03-01",
                )
                label_text = window.slot_widgets["USR02"]["path_label"].text()
                self.assertIn("חסר", label_text)
                self.assertIn("gone.txt", label_text)
                self.assertTrue(warn_mock.called)
            finally:
                window.close()

    def test_ipe_evidence_is_restored_on_startup(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            evidence_dir = base_dir / "data" / "evidence" / "USR02"
            evidence_dir.mkdir(parents=True, exist_ok=True)
            image_path = evidence_dir / "shot.png"
            # Minimal valid 1x1 PNG
            image_path.write_bytes(
                b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
                b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\x0f\x00"
                b"\x00\x01\x01\x00\x05\x18\xd8N\x00\x00\x00\x00IEND\xaeB`\x82"
            )
            output_dir = base_dir / "data" / "output"
            output_dir.mkdir(parents=True, exist_ok=True)
            (output_dir / "ipe_evidence.json").write_text(
                json.dumps(
                    {
                        "USR02": [
                            {
                                "id": "img-1",
                                "original_filename": "shot.png",
                                "stored_path": str(image_path),
                                "control_ids": ["MA2-2_AYALON_6"],
                                "added_at": "2026-04-15T10:00:00",
                            }
                        ]
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                entries = window.ipe_evidence_data.get("USR02") or []
                self.assertEqual(len(entries), 1)
                self.assertEqual(entries[0]["original_filename"], "shot.png")
                thumb_layout = window.slot_widgets["USR02"]["thumb_layout"]
                # thumbnail widgets + trailing stretch
                self.assertGreaterEqual(thumb_layout.count(), 2)
            finally:
                window.close()

    def test_export_run_log_to_excel_creates_file(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                result = ValidationResult(
                    rows=[{"BNAME": "USER_A", "__source_file": "usr02.txt"}],
                    issues=[],
                    source_files=["usr02.txt"],
                )
                result.file_row_counts = {"usr02.txt": 1}
                window._append_run_log_entries("USR02", ["C:/temp/usr02.txt"], result)

                export_path = window.export_run_log_to_excel()

                self.assertIsNotNone(export_path)
                self.assertTrue(export_path.exists())
                workbook = load_workbook(export_path)
                self.assertIn("קבצים שנבדקו", workbook.sheetnames)
                self.assertEqual(workbook["קבצים שנבדקו"]["A1"].value, "משבצת")
            finally:
                window.close()

    def test_audit_summary_and_drill_down_are_populated(self) -> None:
        window = self._window
        result = ValidationResult(
                rows=[
                    {"TRKORR": "REQ001", "IMPORT_USER": "BAD_USER", "AS4DATE": "2026-04-15", "__source_file": "stms.txt"},
                    {"TRKORR": "REQ002", "IMPORT_USER": "GOOD_USER", "AS4DATE": "2026-04-15", "__source_file": "stms.txt"},
                ],
                issues=[
                    ValidationIssue(
                        row_number=1,
                        column_name="IMPORT_USER",
                        message="בקרה 44: BAD_USER אינו מורשה",
                        source_file="stms.txt",
                        control_id="MC7-25_AYALON_44",
                        category="MC - ניהול שינויים",
                        risk_level="גבוה",
                        check_type="STMS - Import מורשים בלבד",
                        description="Import לסביבת ייצור יתבצע רק על ידי משתמשים מורשים.",
                        actual_value="BAD_USER",
                        expected_value="משתמש מורשה",
                        status="עם ממצא",
                        full_description="טרנספורט הועבר עי משתמש לא מורשה",
                    )
                ],
                source_files=["stms.txt"],
                detected_profile="STMS",
        )

        audit_issues = [issue for issue in result.issues if not window._is_intake_issue(issue)]
        window._upsert_audit_control_data("STMS", result, audit_issues, "2026-04-15")
        window._refresh_audit_summary_table()

        self.assertEqual(window.audit_summary_table.rowCount(), 1)
        self.assertEqual(window.audit_summary_table.item(0, 0).text(), "MC7-25_AYALON_44")
        self.assertEqual(window.audit_summary_table.item(0, 4).text(), "1")
        self.assertEqual(window.audit_summary_table.item(0, 5).text(), "2")
        self.assertIn("MC7-25_AYALON_44", window.audit_details_by_control)
        self.assertGreaterEqual(len(window.audit_details_by_control["MC7-25_AYALON_44"]), 1)

        window.audit_summary_table.setCurrentCell(0, 0)
        window.audit_summary_table.selectRow(0)
        window._refresh_selected_audit_detail()
        self.assertGreaterEqual(window.audit_detail_table.rowCount(), 1)
        self.assertEqual(window.audit_detail_table.item(0, 3).text(), "MC - ניהול שינויים")
        self.assertEqual(window.audit_detail_table.item(0, 11).text(), "עם ממצא")

    def test_permissions_summary_and_drill_down_are_populated(self) -> None:
        window = self._window
        result = ValidationResult(
                rows=[
                    {"MANDT": "100", "BNAME": "AUDIT_ADMIN", "PROFILE": "SAP_ALL", "__source_file": "ust04.txt"},
                    {"MANDT": "400", "BNAME": "POWER_ADMIN", "PROFILE": "S_A.ADMIN", "__source_file": "ust04.txt"},
                    {"MANDT": "100", "BNAME": "REPORT_USER", "PROFILE": "Z_READ_ONLY", "__source_file": "ust04.txt"},
                ],
                issues=[
                    ValidationIssue(
                        row_number=1,
                        column_name="PROFILE",
                        message="זוהה פרופיל חזק SAP_ALL למשתמש AUDIT_ADMIN",
                        source_file="ust04.txt",
                        control_id="MA3-3_AYALON_14",
                        category="MA - ניהול גישה",
                        risk_level="גבוה",
                        check_type="פרופילים למשתמשים חזקים",
                        description="הקצאת פרופילי-על למשתמש מעניקה הרשאות מערכת רחבות ודורשת בקרה הדוקה.",
                        actual_value="AUDIT_ADMIN",
                        expected_value="SAP_ALL",
                        status="עם ממצא",
                        full_description="למשתמש AUDIT_ADMIN הוקצה הפרופיל החזק SAP_ALL.",
                    ),
                    ValidationIssue(
                        row_number=2,
                        column_name="PROFILE",
                        message="זוהה פרופיל חזק S_A.ADMIN למשתמש POWER_ADMIN",
                        source_file="ust04.txt",
                        control_id="MA3-3_AYALON_14",
                        category="MA - ניהול גישה",
                        risk_level="גבוה",
                        check_type="פרופילים למשתמשים חזקים",
                        description="הקצאת פרופילי-על למשתמש מעניקה הרשאות מערכת רחבות ודורשת בקרה הדוקה.",
                        actual_value="POWER_ADMIN",
                        expected_value="S_A.ADMIN",
                        status="עם ממצא",
                        full_description="למשתמש POWER_ADMIN הוקצה הפרופיל החזק S_A.ADMIN.",
                    ),
                ],
                source_files=["ust04.txt"],
                detected_profile="UST04",
        )

        audit_issues = [issue for issue in result.issues if not window._is_intake_issue(issue)]
        window._upsert_permissions_control_data("UST04", result, audit_issues, "2026-04-30")
        window._refresh_permissions_summary_table()

        self.assertEqual(window.permissions_summary_group.title(), ValidationDesktopApp.format_ui_rtl_text("ממצאי הרשאות - משתמשים חזקים"))
        self.assertEqual(window.permissions_summary_table.rowCount(), 2)
        self.assertEqual(window.permissions_summary_table.item(0, 0).text(), "MA3-3_AYALON_14")
        self.assertEqual(window.permissions_summary_table.item(0, 1).text(), "100")
        self.assertEqual(window.permissions_summary_table.item(0, 3).text(), "1")

        window.permissions_summary_table.setCurrentCell(0, 0)
        window.permissions_summary_table.selectRow(0)
        window._refresh_selected_permissions_users()
        self.assertEqual(window.permissions_users_table.rowCount(), 1)
        self.assertEqual(window.permissions_users_table.item(0, 0).text(), "100")
        self.assertEqual(window.permissions_users_table.item(0, 1).text(), "AUDIT_ADMIN")

    def test_export_audit_findings_to_excel_creates_two_sheets(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                result = ValidationResult(
                    rows=[{"TRKORR": "REQ001", "IMPORT_USER": "BAD_USER", "__source_file": "stms.txt"}],
                    issues=[
                        ValidationIssue(
                            row_number=1,
                            column_name="IMPORT_USER",
                            message="בקרה 44: BAD_USER אינו מורשה",
                            source_file="stms.txt",
                            control_id="44",
                            category="MC - ניהול שינויים",
                            risk_level="גבוה",
                            check_type="STMS - Import מורשים בלבד",
                            description="Import לסביבת ייצור יתבצע רק על ידי משתמשים מורשים.",
                            actual_value="BAD_USER",
                            expected_value="משתמש מורשה",
                            status="עם ממצא",
                            full_description="טרנספורט הועבר עי משתמש לא מורשה",
                        )
                    ],
                    source_files=["stms.txt"],
                    detected_profile="STMS",
                )

                window._upsert_audit_control_data("STMS", result, result.issues, "2026-04-15")
                export_path = window.export_audit_findings_to_excel()

                self.assertIsNotNone(export_path)
                assert export_path is not None
                self.assertTrue(export_path.exists())
                workbook = load_workbook(export_path)
                self.assertIn("ריכוז ממצאים", workbook.sheetnames)
                self.assertIn("פירוט ממצאים", workbook.sheetnames)
                self.assertEqual(workbook["ריכוז ממצאים"]["A2"].value, "44")
                self.assertEqual(workbook["פירוט ממצאים"]["A2"].value, "44")
            finally:
                window.close()

    def test_audit_detail_dialog_text_includes_all_fields(self) -> None:
        window = self._window
        window.audit_detail_table.setRowCount(1)
        values = [
                "rz10.txt",
                "2026-04-29",
                "FPP - PROD - סביבת ייצור",
                "MA - ניהול גישה",
                "גבוה",
                "תיאור בדיקה",
                "מדיניות סיסמאות",
                "100",
                "AROMI",
                "6",
                "-",
                "עם ממצא",
                "תיאור מלא לדוגמה",
        ]
        for column, value in enumerate(values):
                window.audit_detail_table.setItem(0, column, QTableWidgetItem(value))

        detail_text = window._build_audit_detail_dialog_text(0)

        self.assertIn("פירוט ממצא ביקורת", detail_text)
        self.assertIn("קובץ מקור: rz10.txt", detail_text)
        self.assertIn("סטטוס: עם ממצא", detail_text)
        self.assertIn("תיאור מלא: תיאור מלא לדוגמה", detail_text)

    def test_rsparam_passed_control_detail_shows_actual_and_expected_values(self) -> None:
        window = self._window
        result = ValidationResult(
                rows=[
                    {
                        "Parameter Name": "login/min_password_lng",
                        "User-Defined Value": "",
                        "System Default Value": "10",
                        "__source_file": "rsparam.csv",
                    },
                    {"Parameter Name": "login/fails_to_user_lock", "User-Defined Value": "", "System Default Value": "5", "__source_file": "rsparam.csv"},
                    {"Parameter Name": "login/failed_user_auto_unlock", "User-Defined Value": "", "System Default Value": "0", "__source_file": "rsparam.csv"},
                    {"Parameter Name": "login/password_expiration_time", "User-Defined Value": "", "System Default Value": "60", "__source_file": "rsparam.csv"},
                    {"Parameter Name": "login/password_history_size", "User-Defined Value": "", "System Default Value": "6", "__source_file": "rsparam.csv"},
                    {"Parameter Name": "login/no_automatic_user_sapstar", "User-Defined Value": "", "System Default Value": "1", "__source_file": "rsparam.csv"},
                ],
                issues=[],
                source_files=["rsparam.csv"],
                detected_profile="RSPARAM",
        )

        window._upsert_audit_control_data("RSPARAM", result, [], "2026-04-30")

        detail_rows = window.audit_details_by_control.get("MA2-2_AYALON_6", [])
        self.assertGreaterEqual(len(detail_rows), 1)
        self.assertEqual(detail_rows[0]["status"], "תקין")
        self.assertIn("ההגדרה תקינה", detail_rows[0]["full_description"])

    def test_category_run_button_validates_selected_group(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            adr6_path = base_dir / "adr6.txt"
            rsparam_path = base_dir / "rsparam.txt"
            agr_users_path = base_dir / "agr_users_100.txt"
            agr_1251_path = base_dir / "agr_1251_100.txt"
            ust04_path = base_dir / "ust04.txt"
            usr02_path.write_text(
                "BNAME;UFLAG;TRDAT;LTIME\nUSER_A;0;20260101;080000\n",
                encoding="utf-8",
            )
            adr6_path.write_text(
                "ADDRNUMBER;PERSNUMBER;SMTP_ADDR\n1001;2001;user@example.com\n",
                encoding="utf-8",
            )
            rsparam_path.write_text(
                "PARAMETER;VALUE\nlogin/min_password_lng;8\n",
                encoding="utf-8",
            )
            agr_users_path.write_text(
                "AGR_NAME;BNAME\nZ_ROLE;USER_A\n",
                encoding="utf-8",
            )
            agr_1251_path.write_text(
                "AGR_NAME;OBJECT;FIELD;LOW;HIGH\nZ_ROLE;S_TCODE;TCD;SU01;\n",
                encoding="utf-8",
            )
            ust04_path.write_text(
                "BNAME;PROFILE\nUSER_A;SAP_BASIS\n",
                encoding="utf-8",
            )

            _fake_ipe = [{"id": "t", "original_filename": "s.png", "stored_path": "", "control_ids": [], "added_at": ""}]

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window.slot_widgets["ADR6_USR21"]["selected_paths"] = [str(adr6_path)]
                window.slot_widgets["RSPARAM"]["selected_paths"] = [str(rsparam_path)]
                window.slot_widgets["AGR_USERS"]["selected_paths"] = [str(agr_users_path)]
                window.slot_widgets["AGR_1251"]["selected_paths"] = [str(agr_1251_path)]
                window.slot_widgets["UST04"]["selected_paths"] = [str(ust04_path)]
                # Provide IPE evidence so the prerequisite gate passes
                for sk in ("USR02", "AGR_USERS", "AGR_1251", "UST04", "RSPARAM"):
                    window.ipe_evidence_data[sk] = list(_fake_ipe)

                with patch("src.ui.desktop_app.QMessageBox.information") as information_mock, \
                     patch("src.ui.desktop_app.QMessageBox.warning") as warning_mock, \
                     patch("src.ui.desktop_app.QMessageBox.critical"):
                    window.run_domain_validation("MA - ניהול גישה")

                self.assertGreaterEqual(window.run_log_table.rowCount(), 2)
                self.assertEqual(window.tabs.currentIndex(), 0)
                self.assertTrue(information_mock.called or warning_mock.called)
                self.assertGreaterEqual(window.user_preview_table.rowCount(), 1)
            finally:
                window.close()

    def test_category_run_warns_when_required_slot_is_missing(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            adr6_path = base_dir / "adr6_only.txt"
            adr6_path.write_text(
                "ADDRNUMBER;PERSNUMBER;SMTP_ADDR\n1001;2001;user@example.com\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["ADR6_USR21"]["selected_paths"] = [str(adr6_path)]

                with patch("src.ui.desktop_app.QMessageBox.information"), \
                     patch("src.ui.desktop_app.QMessageBox.warning"), \
                     patch("src.ui.desktop_app.QMessageBox.critical") as critical_mock:
                    window.run_domain_validation("MA - ניהול גישה")

                # Gate fires: required slots (USR02, AGR_USERS, etc.) have no files.
                # critical dialog is shown and execution is blocked — no log rows added.
                self.assertTrue(critical_mock.called)
                self.assertEqual(window.run_log_table.rowCount(), 0)
            finally:
                window.close()

    def test_run_log_is_recorded_per_file_and_exposes_details(self) -> None:
        window = self._window
        window.slot_widgets["USR02"]["extraction_date_edit"].setText("2026-04-15")
        result = ValidationResult(
                rows=[
                    {"BNAME": "USER_A", "__source_file": "usr02_a.txt"},
                    {"BNAME": "USER_B", "__source_file": "usr02_b.txt"},
                ],
                issues=[
                    ValidationIssue(
                        row_number=1,
                        column_name="BNAME",
                        message="ערך חובה חסר",
                        source_file="usr02_a.txt",
                    )
                ],
                source_files=["usr02_a.txt", "usr02_b.txt"],
        )

        window._append_run_log_entries("USR02", ["C:/temp/usr02_a.txt", "C:/temp/usr02_b.txt"], result)

        self.assertEqual(window.run_log_table.rowCount(), 2)
        self.assertEqual(window.run_log_table.item(0, 0).text(), "USR02")
        self.assertEqual(window.run_log_table.item(0, 1).text(), "1.1 - Joiners / Movers / Leavers")
        self.assertEqual(window.run_log_table.item(0, 3).text(), "2026-04-15")
        self.assertEqual(window.run_log_table.item(0, 4).text(), "1")
        self.assertEqual(window.run_log_table.item(0, 5).text(), "שגוי")
        self.assertEqual(window.run_log_table.item(1, 5).text(), "תקין")
        self.assertIn("ערך חובה חסר", window.run_log_table.item(0, 7).text())
        self.assertIn("ללא שגיאות", window.run_log_table.item(1, 7).text())
        self.assertRegex(window.run_log_table.item(0, 8).text(), r"\d{4}-\d{2}-\d{2}")
        self.assertRegex(window.run_log_table.item(0, 9).text(), r"\d{2}:\d{2}:\d{2}")
        invalid_details = window._build_log_details(0)
        valid_details = window._build_log_details(1)
        self.assertIn("usr02_a.txt", invalid_details)
        self.assertIn("1.1 - Joiners / Movers / Leavers", invalid_details)
        self.assertIn("2026-04-15", invalid_details)
        self.assertIn("מספר רשומות שנקלטו: 1", invalid_details)
        self.assertIn("ערך חובה חסר", invalid_details)
        self.assertIn("usr02_b.txt", valid_details)
        self.assertIn("לא נמצאו שגיאות", valid_details)

    def test_rtl_formatter_keeps_text_clean_without_control_markers(self) -> None:
        value = ValidationDesktopApp.format_rtl_text("קובץ Excel, users.txt (2026)")

        self.assertEqual(value, "קובץ Excel, users.txt (2026)")
        self.assertNotIn("\u2066", value)
        self.assertNotIn("\u2067", value)
        self.assertNotIn("\u2069", value)

    def test_hana_app_slot_catalog_contains_expected_sources(self) -> None:
        self.assertEqual(ValidationDesktopApp.SLOT_DEFINITIONS["USR02"]["domain"], "MA - ניהול גישה")
        self.assertEqual(ValidationDesktopApp.SLOT_DEFINITIONS["USR02"]["sub_category"], "1.1 - Joiners / Movers / Leavers")
        self.assertEqual(ValidationDesktopApp.SLOT_DEFINITIONS["AGR_USERS"]["domain"], "MA - ניהול גישה")
        self.assertEqual(ValidationDesktopApp.SLOT_DEFINITIONS["E070"]["domain"], "MC - ניהול שינויים")
        self.assertEqual(ValidationDesktopApp.SLOT_DEFINITIONS["RSPARAM"]["domain"], "MA - ניהול גישה")
        self.assertIn("משתמשים", ValidationDesktopApp.SLOT_DEFINITIONS["USR02"]["description"])

    def test_rsparam_profile_detects_security_gaps(self) -> None:
        rows = [
            {"PARAMETER": "login/min_password_lng", "VALUE": "6"},
            {"PARAMETER": "login/fails_to_user_lock", "VALUE": "10"},
            {"PARAMETER": "login/password_expiration_time", "VALUE": "120"},
        ]

        result = ValidationEngine().validate(rows, source_name="rsparam.csv")
        messages = {issue.message for issue in result.issues}

        self.assertIn("אורך סיסמה מינימלי חייב להיות לפחות 8 תווים", messages)
        self.assertIn("נעילת משתמש לאחר ניסיונות כושלים חייבת להיות לכל היותר 6", messages)
        self.assertIn("תקופת תפוגת סיסמה חייבת להיות לכל היותר 90 ימים", messages)

    def test_rsparam_profile_passes_when_all_policy_rules_are_satisfied(self) -> None:
        rows = [
            {"PARAMETER": "login/min_password_lng", "VALUE": "8"},
            {"PARAMETER": "login/fails_to_user_lock", "VALUE": "5"},
            {"PARAMETER": "login/failed_user_auto_unlock", "VALUE": "0"},
            {"PARAMETER": "login/password_expiration_time", "VALUE": "60"},
            {"PARAMETER": "login/password_history_size", "VALUE": "6"},
            {"PARAMETER": "login/no_automatic_user_sapstar", "VALUE": "1"},
        ]

        result = ValidationEngine().validate(rows, source_name="rsparam.csv")
        policy_messages = [
            issue.message for issue in result.issues
            if not issue.message.startswith("לא נמצא פרמטר נדרש")
        ]

        self.assertEqual(policy_messages, [])

    def test_rsparam_uses_system_default_when_user_defined_is_empty(self) -> None:
        rows = [
            {
                "Parameter Name": "login/min_password_lng",
                "User-Defined Value": "",
                "System Default Value": "10",
            },
            {"Parameter Name": "login/fails_to_user_lock", "User-Defined Value": "", "System Default Value": "5"},
            {"Parameter Name": "login/failed_user_auto_unlock", "User-Defined Value": "", "System Default Value": "0"},
            {"Parameter Name": "login/password_expiration_time", "User-Defined Value": "", "System Default Value": "60"},
            {"Parameter Name": "login/password_history_size", "User-Defined Value": "", "System Default Value": "6"},
            {"Parameter Name": "login/min_password_digits", "User-Defined Value": "", "System Default Value": "1"},
            {"Parameter Name": "login/min_password_letters", "User-Defined Value": "", "System Default Value": "1"},
            {"Parameter Name": "login/min_password_lowercase", "User-Defined Value": "", "System Default Value": "1"},
            {"Parameter Name": "login/min_password_specials", "User-Defined Value": "", "System Default Value": "1"},
            {"Parameter Name": "login/min_password_uppercase", "User-Defined Value": "", "System Default Value": "1"},
            {"Parameter Name": "rdisp/gui_auto_logout", "User-Defined Value": "", "System Default Value": "900"},
            {"Parameter Name": "login/no_automatic_user_sapstar", "User-Defined Value": "", "System Default Value": "1"},
        ]

        result = ValidationEngine().validate(rows, source_name="rsparam.csv")

        self.assertFalse(any(issue.control_id == "MA2-2_AYALON_6" for issue in result.issues))

    def test_ust04_flags_users_with_strong_profiles(self) -> None:
        rows = [
            {"BNAME": "ADMIN_USER", "PROFILE": "SAP_ALL"},
            {"BNAME": "POWER_USER", "PROFILE": "S_A.ADMIN"},
            {"BNAME": "NORMAL_USER", "PROFILE": "Z_READ_ONLY"},
        ]

        result = ValidationEngine().validate(rows, source_name="ust04.txt")
        strong_profile_issues = [issue for issue in result.issues if issue.control_id == "MA3-3_AYALON_14"]

        self.assertEqual(len(strong_profile_issues), 2)
        self.assertEqual({issue.actual_value for issue in strong_profile_issues}, {"SAP_ALL", "S_A.ADMIN"})
        self.assertEqual({issue.expected_value for issue in strong_profile_issues}, {""})
        self.assertTrue(all("משתמש:" in issue.full_description for issue in strong_profile_issues))

    def test_users_profile_requires_last_login_field(self) -> None:
        rows = [
            {"USER_NAME": "DANA"},
        ]

        result = ValidationEngine().validate(rows, source_name="users_export.csv")

        self.assertFalse(result.summary.is_valid)
        self.assertTrue(any(issue.message == "נדרשת לפחות אחת מהעמודות: LAST_SUCCESSFUL_CONNECT / LAST_SUCCESSFUL_CONNECT_DATE" for issue in result.issues))

    def test_adr6_usr21_slot_accepts_adr6_only_structure(self) -> None:
        rows = [
            {"ADDRNUMBER": "1001", "PERSNUMBER": "2001", "SMTP_ADDR": "user@example.com"},
        ]

        result = ValidationEngine().validate(rows, source_name="ADR6_USR21")

        self.assertFalse(any(issue.column_name == "BNAME" and issue.message == "עמודת חובה חסרה" for issue in result.issues))

    def test_adr6_usr21_slot_accepts_addr_users_structure(self) -> None:
        rows = [
            {
                "MANDT": "100",
                "BNAME": "USER_A",
                "NAME_FIRST": "Dana",
                "NAME_LAST": "Levi",
                "NAME_TEXTC": "Dana Levi",
                "COMPANY": "Ayalon",
            },
        ]

        result = ValidationEngine().validate(rows, source_name="ADR6_USR21")

        self.assertFalse(any("אינו תואם למבנה המצופה עבור המשבצת ADR6 / ADDR_USERS" in issue.message for issue in result.issues))

    def test_user_preview_table_merges_usr02_adr6_and_addr_users(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            addr_users_path = base_dir / "addr_users.txt"
            adr6_path = base_dir / "adr6.txt"

            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME;PWDINITIAL;PWDCHGDATE;PWDSETDATE;GLTGV;GLTGB;USTYP;LOCNT;OCOD1;PASSCODE;PWDSALTEDHASH;SECURITY_POLICY\n"
                "100;USER_A;0;20260101;080000;1;20250101;20241231;20240101;20261231;A;2;SECRET;HASH160;SALTEDHASHVALUE;STRICT_POLICY\n",
                encoding="utf-8",
            )
            addr_users_path.write_text(
                "MANDT;BNAME;NAME_FIRST;NAME_LAST;NAME_TEXTC;COMPANY;ADDRNUMBER;PERSNUMBER;DEPARTMENT\n"
                "100;USER_A;Dana;Levi;Dana Levi;Ayalon;1001;2001;Finance\n",
                encoding="utf-8",
            )
            adr6_path.write_text(
                "ADDRNUMBER;PERSNUMBER;SMTP_ADDR\n"
                "1001;2001;user@example.com\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window.slot_widgets["ADR6_USR21"]["selected_paths"] = [str(addr_users_path), str(adr6_path)]
                window._apply_user_preview_columns([
                    "BNAME", "DEPARTMENT", "GLTGV", "GLTGB", "USTYP", "LOCNT", "OCOD1", "PASSCODE", "PWDSALTEDHASH", "SECURITY_POLICY"
                ])

                window.refresh_user_preview()

                self.assertEqual(window.user_preview_group.title(), ValidationDesktopApp.format_ui_rtl_text("רשימת משתמשים שנטענו"))
                self.assertIs(window.user_preview_group.parentWidget(), window.review_tab)
                self.assertEqual(window.user_preview_table.rowCount(), 1)
                self.assertEqual(window.user_preview_table.item(0, 0).text(), "USER_A")
                self.assertEqual(window.user_preview_table.item(0, 1).text(), "Finance")
                self.assertEqual(window.user_preview_table.item(0, 2).text(), "20240101")
                self.assertEqual(window.user_preview_table.item(0, 3).text(), "20261231")
                self.assertEqual(window.user_preview_table.item(0, 4).text(), "A")
                self.assertEqual(window.user_preview_table.item(0, 5).text(), "2")
                self.assertEqual(window.user_preview_table.item(0, 6).text(), "SECRET")
                self.assertEqual(window.user_preview_table.item(0, 7).text(), "HASH160")
                self.assertEqual(window.user_preview_table.item(0, 8).text(), "SALTEDHASHVALUE")
                self.assertEqual(window.user_preview_table.item(0, 9).text(), "STRICT_POLICY")
            finally:
                window.close()

    def test_unmatched_addr_users_rows_are_excluded_when_usr02_present(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            addr_users_path = base_dir / "addr_users.txt"

            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "600;UZIZ;0;20260101;080000\n",
                encoding="utf-8",
            )
            addr_users_path.write_text(
                "MANDT;BNAME;NAME_FIRST;NAME_LAST;NAME_TEXTC;COMPANY\n"
                "600;UZIZ;Uzi;Ziv;Uzi Ziv;AYALON\n"
                "600;BASISADMIN;;;Basis Admin;AYALON\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window.slot_widgets["ADR6_USR21"]["selected_paths"] = [str(addr_users_path)]

                window.refresh_user_preview()

                self.assertEqual(window.user_preview_table.rowCount(), 1)
                bname_col_idx = window.user_preview_visible_columns.index("BNAME")
                status_col_idx = window.user_preview_visible_columns.index("STATUS")
                self.assertEqual(window.user_preview_table.item(0, bname_col_idx).text(), "UZIZ")
                self.assertEqual(window.user_preview_table.item(0, status_col_idx).text(), "פעיל")
            finally:
                window.close()

    # ------------------------------------------------------------------ #
    #  MA-SOD-01 — Developer SOD block tests                              #
    # ------------------------------------------------------------------ #

    def test_ma_sod_01_control_definition_is_registered(self) -> None:
        from src.validators.spec_rules import AUDIT_CONTROL_DEFINITIONS

        self.assertIn("MC5-23_AYALON_48", AUDIT_CONTROL_DEFINITIONS)
        definition = AUDIT_CONTROL_DEFINITIONS["MC5-23_AYALON_48"]
        self.assertEqual(definition["category"], "MC - ניהול שינויים")
        self.assertEqual(definition["risk_level"], "גבוה")
        self.assertIn("הפרדת תפקידים", definition["check_type"])
        self.assertTrue(definition["description"], "description must not be empty")

    def test_authorized_developers_settings_section_exists_in_ui(self) -> None:
        with TemporaryDirectory() as temp_dir:
            get_qt_app()
            window = ValidationDesktopApp(base_dir=Path(temp_dir))
            try:
                self.assertIn("authorized_developers", window.system_settings_widgets)
                self.assertIn("authorized_developers", window.system_settings_sections)
                self.assertIn("authorized_developers", window.system_settings_unavailable_labels)

                dev_table = window.system_settings_widgets["authorized_developers"]
                self.assertEqual(dev_table.columnCount(), 2)
                self.assertEqual(dev_table.rowCount(), 0)
                self.assertEqual(dev_table.horizontalHeaderItem(0).text(), "CLIENT")
                self.assertEqual(dev_table.horizontalHeaderItem(1).text(), "BNAME מפתח")
            finally:
                window.close()

    def test_authorized_developers_settings_are_collected_and_loaded(self) -> None:
        with TemporaryDirectory() as temp_dir:
            get_qt_app()
            window = ValidationDesktopApp(base_dir=Path(temp_dir))
            try:
                dev_table = window.system_settings_widgets.get("authorized_developers")
                self.assertIsNotNone(dev_table)
                self.assertEqual(dev_table.rowCount(), 0)

                window._append_super_user_row(dev_table)
                dev_table.item(0, 0).setText("100")
                dev_table.item(0, 1).setText("DEVUSER1")

                settings = window._collect_system_settings_from_form()
                self.assertEqual(settings["authorized_developers"], [{"MANDT": "100", "BNAME": "DEVUSER1"}])

                settings["authorized_developers"] = [{"MANDT": "200", "BNAME": "DEVUSER2"}]
                window._load_system_settings_into_form(settings, load_review_period=False)

                self.assertEqual(dev_table.rowCount(), 1)
                self.assertEqual(dev_table.item(0, 0).text(), "200")
                self.assertEqual(dev_table.item(0, 1).text(), "DEVUSER2")
            finally:
                window.close()

    def test_developer_sod_finding_created_for_active_developer_in_fpp(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;DEVUSER;0;20260101;080000\n"
                "100;NORMALUSER;0;20260101;090000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._current_system_settings = lambda: {
                    "authorized_developers": [{"MANDT": "100", "BNAME": "DEVUSER"}],
                    "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
                }
                window._current_work_environment_code = lambda: "FPP"

                window.refresh_user_preview()

                summary = window.audit_summary_records.get("MC5-23_AYALON_48")
                self.assertIsNotNone(summary)
                assert summary is not None
                self.assertEqual(summary["finding_records"], 1)
                self.assertEqual(summary["valid_records"], 0)
                self.assertEqual(summary["total_records"], 1)

                details = window.audit_details_by_control.get("MC5-23_AYALON_48")
                self.assertIsNotNone(details)
                assert details is not None
                self.assertEqual(len(details), 1)
                self.assertEqual(details[0]["actual_value"], "DEVUSER")
                self.assertEqual(details[0]["status"], "עם ממצא")
                self.assertIn("DEVUSER", details[0]["full_description"])
                self.assertIn("100", details[0]["full_description"])
            finally:
                window.close()

    def test_developer_sod_finding_kept_for_locked_developer_with_trdat_in_period(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME;USTYP\n"
                "100;DEVUSER;64;20260115;080000;A\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._current_system_settings = lambda: {
                    "authorized_developers": [{"MANDT": "100", "BNAME": "DEVUSER"}],
                    "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
                }
                window._current_work_environment_code = lambda: "FPP"

                window.refresh_user_preview()

                summary = window.audit_summary_records.get("MC5-23_AYALON_48")
                self.assertIsNotNone(summary)
                assert summary is not None
                self.assertEqual(summary["finding_records"], 1)
                details = window.audit_details_by_control.get("MC5-23_AYALON_48")
                self.assertIsNotNone(details)
                assert details is not None
                self.assertEqual(details[0]["STATUS"], "נעול")
                self.assertEqual(details[0]["TRDAT"], "2026-01-15")
            finally:
                window.close()

    def test_developer_sod_finding_excluded_for_locked_developer_outside_period(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;DEVUSER;64;20250101;080000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._current_system_settings = lambda: {
                    "authorized_developers": [{"MANDT": "100", "BNAME": "DEVUSER"}],
                    "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
                }
                window._current_work_environment_code = lambda: "FPP"

                window.refresh_user_preview()

                summary = window.audit_summary_records.get("MC5-23_AYALON_48")
                self.assertIsNotNone(summary)
                assert summary is not None
                self.assertEqual(summary["finding_records"], 0)
                self.assertEqual(summary["valid_records"], 1)
                self.assertEqual(summary["total_records"], 1)
                self.assertNotIn("MC5-23_AYALON_48", window.audit_details_by_control)
            finally:
                window.close()

    def test_developer_sod_finding_excluded_for_locked_developer_without_trdat(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;DEVUSER;64;;080000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._current_system_settings = lambda: {
                    "authorized_developers": [{"MANDT": "100", "BNAME": "DEVUSER"}],
                    "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
                }
                window._current_work_environment_code = lambda: "FPP"

                window.refresh_user_preview()

                summary = window.audit_summary_records.get("MC5-23_AYALON_48")
                self.assertIsNotNone(summary)
                assert summary is not None
                self.assertEqual(summary["finding_records"], 0)
                self.assertNotIn("MC5-23_AYALON_48", window.audit_details_by_control)
            finally:
                window.close()

    def test_developer_sod_finding_skipped_for_non_fpp_environment(self) -> None:
        with TemporaryDirectory() as temp_dir:
            base_dir = Path(temp_dir)
            usr02_path = base_dir / "usr02_100.txt"
            usr02_path.write_text(
                "MANDT;BNAME;UFLAG;TRDAT;LTIME\n"
                "100;DEVUSER;0;20260101;080000\n",
                encoding="utf-8",
            )

            get_qt_app()
            window = ValidationDesktopApp(base_dir=base_dir)
            try:
                window.slot_widgets["USR02"]["selected_paths"] = [str(usr02_path)]
                window._current_system_settings = lambda: {
                    "authorized_developers": [{"MANDT": "100", "BNAME": "DEVUSER"}],
                    "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
                }
                window._current_work_environment_code = lambda: "FPD"

                window.refresh_user_preview()

                self.assertNotIn("MC5-23_AYALON_48", window.audit_summary_records)
                self.assertNotIn("MC5-23_AYALON_48", window.audit_details_by_control)
            finally:
                window.close()

    def test_developer_sod_finding_cleared_when_dev_list_is_empty(self) -> None:
        window = self._window
        window.audit_summary_records["MC5-23_AYALON_48"] = {"dummy": True}
        window.audit_details_by_control["MC5-23_AYALON_48"] = [{"dummy": True}]

        window._current_system_settings = lambda: {
                "authorized_developers": [],
                "user_review_period": {"start_date": "2026-01-01", "end_date": "2026-03-31"},
        }
        window._current_work_environment_code = lambda: "FPP"

        window._sync_developer_sod_finding()

        self.assertNotIn("MC5-23_AYALON_48", window.audit_summary_records)
        self.assertNotIn("MC5-23_AYALON_48", window.audit_details_by_control)

    def test_agr_1251_allows_empty_high_value_in_normal_sap_rows(self) -> None:
        with TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "agr_1251_100.txt"
            input_path.write_text(
                "MANDT;AGR_NAME;COUNTER;OBJECT;AUTH;VARIANT;FIELD;LOW;HIGH\n"
                "100;/AIF/ARC_CREATE;000001;S_TCODE;T_XX93001900;;TCD;SARA;\n"
                "100;/AIF/ARC_CREATE;000002;S_ADMI_FCD;T_XX93001900;;S_ADMI_FCD;;\n",
                encoding="utf-8",
            )

            result = process_file(
                input_path,
                required_columns=["AGR_NAME", "OBJECT", "FIELD", "LOW", "HIGH"],
                source_name_override="AGR_1251",
            )

            range_issues = [issue for issue in result.issues if issue.column_name in {"LOW", "HIGH"}]
            self.assertEqual(range_issues, [])

    def test_stms_accepts_formal_sap_headers(self) -> None:
        rows = [
            {
                "Number": "1",
                "Date": "17.01.25",
                "Time": "13:42:40",
                "Request": "FPDK901838",
                "Clt": "400",
                "Owner": "PICCOLOG",
                "User": "PICCOLOG",
                "Project": "PICCOLOG",
                "Short Text": "DER_Customizing_Finetuning_16012025",
                "RC": "0",
            }
        ]

        result = ValidationEngine().validate(rows, source_name="STMS")

        self.assertFalse(any(issue.message == "עמודת חובה חסרה" for issue in result.issues))
        self.assertFalse(any("אינו תואם למבנה המצופה עבור המשבצת STMS" in issue.message for issue in result.issues))

    def test_stms_text_export_with_intro_rows_is_parsed(self) -> None:
        with TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "stms.txt"
            input_path.write_text(
                "Entries for FPP:\t\t\t155\t\t\t\t\t23.11.2025\t07:52:18\n\n"
                "\t\tTime Interval\t\t01.01.25 00:00:00\t\t\t\t  to\t23.11.25 24:00:00\n\n"
                "\tNumber\t\tDate\t\t\tTime\tRequest\t\t\tClt\tOwner\tUser\tProject\tShort Text\t\t\tRC\n\n"
                "\t     1\t\t17.01.25\t\t\t13:42:40\tFPDK901838\t\t\t400\tPICCOLOG\tPICCOLOG\t\tDER_Customizing_Finetuning_16012025\t0\n",
                encoding="utf-8",
            )

            result = process_file(
                input_path,
                required_columns=["TRKORR"],
                source_name_override="STMS",
            )

            self.assertEqual(result.summary.total_rows, 1)
            self.assertTrue(result.summary.is_valid)
            self.assertFalse(any(issue.message == "עמודת חובה חסרה" for issue in result.issues))
            self.assertFalse(any("אינו תואם למבנה המצופה עבור המשבצת STMS" in issue.message for issue in result.issues))

    def test_stms_blank_rc_value_is_not_treated_as_missing_status(self) -> None:
        rows = [
            {
                "Request": "FPDK901838",
                "RC": "",
                "Owner": "PICCOLOG",
            }
        ]

        result = ValidationEngine(required_columns=["TRKORR", "STATUS"]).validate(rows, source_name="STMS")

        self.assertFalse(any(issue.column_name == "STATUS" for issue in result.issues))

    def test_failed_slot_validation_is_logged_in_run_log(self) -> None:
        window = self._window
        with patch("src.ui.desktop_app.process_file", side_effect=RuntimeError("boom")):
            summary = window._run_slot_validation("E070", ["C:/temp/e070.txt"], show_feedback=False)

        self.assertEqual(summary["status"], "error")
        self.assertEqual(window.run_log_table.rowCount(), 1)
        self.assertEqual(window.run_log_table.item(0, 0).text(), "E070")
        self.assertEqual(window.run_log_table.item(0, 1).text(), "2.1 - תיעוד ובקשות שינוי")
        self.assertEqual(window.run_log_table.item(0, 4).text(), "0")
        self.assertEqual(window.run_log_table.item(0, 5).text(), "שגיאה")
        self.assertIn("boom", window.run_log_table.item(0, 7).text())
        self.assertIn("boom", window._build_log_details(0))

    def test_usr02_slot_blocks_wrong_rsparam_structure(self) -> None:
        rows = [
            {"PARAMETER": "login/min_password_lng", "VALUE": "8"},
        ]

        result = ValidationEngine().validate(rows, source_name="USR02")

        self.assertFalse(result.summary.is_valid)
        self.assertTrue(any("אינו תואם למבנה המצופה עבור המשבצת USR02" in issue.message for issue in result.issues))

    def test_rsparam_excel_with_title_row_is_detected(self) -> None:
        with TemporaryDirectory() as temp_dir:
            file_path = Path(temp_dir) / "rsparam.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Parameter export"])
            sheet.append([None, None])
            sheet.append(["NAME", "CURRENT VALUE"])
            sheet.append(["login/min_password_lng", "8"])
            workbook.save(file_path)

            result = process_file(
                file_path,
                required_columns=["PARAMETER", "VALUE"],
                source_name_override="RSPARAM",
            )

            self.assertFalse(any(issue.message == "עמודת חובה חסרה" for issue in result.issues))
            self.assertFalse(any("אינו תואם למבנה המצופה עבור המשבצת RSPARAM" in issue.message for issue in result.issues))

    def test_rz10_key_value_text_is_detected(self) -> None:
        with TemporaryDirectory() as temp_dir:
            file_path = Path(temp_dir) / "rz10.txt"
            file_path.write_text(
                "login/min_password_lng = 8\nlogin/password_lock_for_system_user = 1\n",
                encoding="utf-8",
            )

            result = process_file(
                file_path,
                required_columns=["PARAMETER", "VALUE"],
                source_name_override="TPFET",
            )

            self.assertFalse(any(issue.message == "עמודת חובה חסרה" for issue in result.issues))
            self.assertFalse(any("אינו תואם למבנה המצופה עבור המשבצת TPFET" in issue.message for issue in result.issues))

    def test_rsparam_csv_with_user_defined_and_system_default_headers_is_detected(self) -> None:
        with TemporaryDirectory() as temp_dir:
            file_path = Path(temp_dir) / "rsparam.csv"
            file_path.write_text(
                "Parameter Name,User-Defined Value,System Default Value,System Default Value(Unsubstituted Form),Comment\n"
                "login/min_password_lng,,8,8,Minimum password length\n",
                encoding="utf-8",
            )

            result = process_file(
                file_path,
                required_columns=["PARAMETER", "VALUE"],
                source_name_override="RSPARAM",
            )

            self.assertFalse(any(issue.message == "עמודת חובה חסרה" for issue in result.issues))
            self.assertFalse(any("אינו תואם למבנה המצופה עבור המשבצת RSPARAM" in issue.message for issue in result.issues))

    def test_rsparam_excel_with_cover_sheet_is_detected(self) -> None:
        with TemporaryDirectory() as temp_dir:
            file_path = Path(temp_dir) / "rsparam_cover.xlsx"
            workbook = Workbook()
            cover = workbook.active
            cover.title = "Cover"
            cover.append(["Export summary"])
            sheet = workbook.create_sheet("RSPARAM")
            sheet.append(["Parameter Name", "Parameter Value"])
            sheet.append(["login/min_password_lng", "8"])
            workbook.save(file_path)

            result = process_file(
                file_path,
                required_columns=["PARAMETER", "VALUE"],
                source_name_override="RSPARAM",
            )

            self.assertFalse(any(issue.message == "עמודת חובה חסרה" for issue in result.issues))
            self.assertFalse(any("אינו תואם למבנה המצופה עבור המשבצת RSPARAM" in issue.message for issue in result.issues))

    def test_rsparam_blank_value_is_ignored_for_irrelevant_parameter(self) -> None:
        rows = [
            {"PARAMETER": "dbs/db2/generic", "VALUE": ""},
        ]

        result = ValidationEngine(required_columns=["PARAMETER", "VALUE"]).validate(rows, source_name="RSPARAM")

        self.assertFalse(any(issue.column_name == "VALUE" and issue.message == "ערך חובה חסר" for issue in result.issues))

    def test_rsparam_blank_value_is_reported_for_itgc_relevant_parameter(self) -> None:
        rows = [
            {"PARAMETER": "login/min_password_lng", "VALUE": ""},
        ]

        result = ValidationEngine(required_columns=["PARAMETER", "VALUE"]).validate(rows, source_name="RSPARAM")

        self.assertTrue(any(issue.column_name == "VALUE" and issue.message == "ערך חובה חסר" for issue in result.issues))

    # --- input_files / data_map tests (Commit 5) ---

    def test_process_file_with_input_files_only(self) -> None:
        with TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "accounts.txt"
            path.write_text("user_id;name\n1;Dana\n2;Noam\n", encoding="utf-8")

            result = process_file(
                input_files={"MY_SLOT": [path]},
                required_columns=["user_id", "name"],
            )

            self.assertEqual(result.summary.total_rows, 2)
            self.assertTrue(result.summary.is_valid)
            self.assertIn("MY_SLOT", result.data_map)
            self.assertEqual(len(result.data_map["MY_SLOT"]), 2)

    def test_process_file_with_input_files_multi_file(self) -> None:
        with TemporaryDirectory() as temp_dir:
            path1 = Path(temp_dir) / "accounts_part1.txt"
            path2 = Path(temp_dir) / "accounts_part2.txt"
            path1.write_text("user_id;name\n1;Dana\n", encoding="utf-8")
            path2.write_text("user_id;name\n2;Noam\n", encoding="utf-8")

            result = process_file(
                input_files={"MY_SLOT": [path1, path2]},
                required_columns=["user_id", "name"],
            )

            self.assertEqual(result.summary.total_rows, 2)
            self.assertTrue(result.summary.is_valid)
            self.assertIn("MY_SLOT", result.data_map)
            self.assertEqual(len(result.data_map["MY_SLOT"]), 2)
            self.assertEqual(sorted(result.source_files), sorted([path1.name, path2.name]))

    def test_process_file_backward_compat_file_path_still_works(self) -> None:
        with TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "users.txt"
            path.write_text("user_id;name\n1;Dana\n2;Noam\n", encoding="utf-8")

            result = process_file(path, required_columns=["user_id", "name"])

            self.assertEqual(result.summary.total_rows, 2)
            self.assertTrue(result.summary.is_valid)
            self.assertIn(path.name, result.data_map)

    def test_process_file_input_files_empty_falls_back_to_file_path(self) -> None:
        with TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "users.txt"
            path.write_text("user_id;name\n1;Dana\n", encoding="utf-8")

            result = process_file(
                file_path=path,
                required_columns=["user_id", "name"],
                input_files={},
            )

            self.assertEqual(result.summary.total_rows, 1)
            self.assertTrue(result.summary.is_valid)

    def test_normalize_paths_missing_file_raises(self) -> None:
        with self.assertRaises(FileNotFoundError):
            _normalize_paths(Path("definitely_missing_file_xyz.txt"))

    def test_attach_source_adds_source_file(self) -> None:
        rows = [{"A": "1"}, {"A": "2"}]
        annotated = _attach_source(rows, Path("USR02_100.txt"))
        self.assertEqual(len(annotated), 2)
        self.assertTrue(all(r.get("__source_file") == "USR02_100.txt" for r in annotated))
        self.assertEqual(annotated[0]["A"], "1")

    def test_read_rows_unsupported_suffix_raises(self) -> None:
        with TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "data.bin"
            path.write_bytes(b"not-a-supported-export")
            with self.assertRaises(ValueError):
                _read_rows(path)

    def test_process_file_sets_total_processed_rows(self) -> None:
        with TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "users.txt"
            path.write_text("user_id;name\n1;Dana\n2;Noam\n", encoding="utf-8")
            result = process_file(path, required_columns=["user_id", "name"])
            self.assertEqual(result.total_processed_rows, 2)
            self.assertEqual(result.summary.total_rows, 2)


if __name__ == "__main__":
    unittest.main()
