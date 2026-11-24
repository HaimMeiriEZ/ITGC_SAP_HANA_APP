"""TRDAT optional for USR02 intake; empty TRDAT becomes an audit finding."""

from __future__ import annotations

import os
import unittest

from src.validators.engine import ValidationEngine
from src.validators.spec_rules import (
    PROFILE_REQUIRED_ANY_GROUPS,
    PROFILE_STRUCTURE_RULES,
    build_strong_profile_issues,
)


class TrdatOptionalIntakeTests(unittest.TestCase):
    def test_spec_rules_no_longer_require_trdat_or_ltime(self) -> None:
        self.assertEqual(PROFILE_REQUIRED_ANY_GROUPS.get("USR02"), [])
        structure = PROFILE_STRUCTURE_RULES["USR02"]
        self.assertNotIn("required_one_of", structure)
        self.assertEqual(structure["required_all"], ["BNAME", "UFLAG"])

    def test_empty_trdat_is_not_intake_error_with_default_required_columns(self) -> None:
        rows = [
            {
                "Cl.": "100",
                "User Name": "NEVER_LOGIN",
                "User Lock Status": "0",
                "Last Logon Date": "",
                "Last Logon Time": "",
                "User Type": "A",
                "__source_file": "usr02.xlsx",
            }
        ]
        result = ValidationEngine(required_columns=["BNAME", "UFLAG"]).validate(
            rows, source_name="USR02"
        )
        missing_trdat = [
            issue
            for issue in result.issues
            if "ערך חובה חסר" in issue.message and issue.column_name in {"TRDAT", "LTIME"}
        ]
        self.assertEqual(missing_trdat, [])
        structure_missing = [
            issue
            for issue in result.issues
            if "נדרשת לפחות" in issue.message and ("TRDAT" in issue.message or "LTIME" in issue.message)
        ]
        self.assertEqual(structure_missing, [])


def _pyside_available() -> bool:
    try:
        from PySide6.QtWidgets import QApplication  # noqa: F401
        return True
    except Exception:
        return False


@unittest.skipUnless(_pyside_available(), "PySide6 unavailable in this environment")
class NeverLoginFindingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication

        cls.app = QApplication.instance() or QApplication([])

    def test_dialog_user_without_trdat_gets_never_login_finding(self) -> None:
        from src.ui.desktop_app import ValidationDesktopApp

        window = ValidationDesktopApp()
        entry = {
            "MANDT": "100",
            "BNAME": "NEVER_LOGIN",
            "USTYP": "A",
            "UFLAG": "0",
            "TRDAT": "",
            "STATUS": "פעיל",
            "WORK_ENVIRONMENT": "FPP - PROD",
        }
        text = window._build_user_findings_description(entry, "2026-11-12")
        self.assertIn("טרם התחבר", text)
        self.assertIn("Last Logon Date", text)
        window.close()

    def test_dialog_user_with_trdat_does_not_get_never_login_finding(self) -> None:
        from src.ui.desktop_app import ValidationDesktopApp

        window = ValidationDesktopApp()
        entry = {
            "MANDT": "100",
            "BNAME": "ACTIVE_USER",
            "USTYP": "A",
            "UFLAG": "0",
            "TRDAT": "2026-10-01",
            "STATUS": "פעיל",
            "WORK_ENVIRONMENT": "FPP - PROD",
        }
        text = window._build_user_findings_description(entry, "2026-11-12")
        self.assertNotIn("טרם התחבר", text)
        window.close()


class Ust04ProfileRegressionTests(unittest.TestCase):
    def test_ust04_uses_profile_not_profs(self) -> None:
        rows = [
            {
                "MANDT": "100",
                "BNAME": "ADMIN",
                "PROFILE": "SAP_ALL",
                "__source_file": "ust04.xlsx",
            }
        ]
        issues = build_strong_profile_issues("UST04", rows, strong_profiles_override=["SAP_ALL"])
        self.assertEqual(len(issues), 1)
        self.assertEqual(issues[0].control_id, "MA3-3_AYALON_14")
        self.assertIn("SAP_ALL", issues[0].actual_value)


if __name__ == "__main__":
    unittest.main()
