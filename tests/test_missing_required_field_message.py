"""Ensure missing required-value errors name the field for intake diagnosis."""

from __future__ import annotations

import unittest

from src.models.validation_result import ValidationIssue
from src.validators.engine import ValidationEngine
from src.validators.intake_rules import intake_failure_reasons, summarize_intake_issues


class MissingRequiredFieldMessageTests(unittest.TestCase):
    def test_usr02_empty_last_logon_mentions_trdat_and_source_header(self) -> None:
        rows = [
            {
                "Cl.": "100",
                "User Name": "NEVER_LOGIN",
                "User Lock Status": "0",
                "Last Logon Date": "",
                "Last Logon Time": "",
                "User Type": "A",
                "__source_file": "usr02_100.xlsx",
            }
        ]
        result = ValidationEngine(
            required_columns=["BNAME", "UFLAG", "TRDAT", "LTIME"]
        ).validate(rows, source_name="USR02")

        missing_value_issues = [
            issue for issue in result.issues if "ערך חובה חסר" in issue.message
        ]
        self.assertGreaterEqual(len(missing_value_issues), 1)

        messages = " | ".join(issue.message for issue in missing_value_issues)
        columns = {issue.column_name for issue in missing_value_issues}
        self.assertTrue({"TRDAT", "LTIME"} & columns)
        self.assertTrue(
            "Last Logon Date" in messages or "Last Logon Time" in messages,
            msg=f"expected source header in messages: {messages}",
        )

        preview = summarize_intake_issues(missing_value_issues)
        self.assertIn("ערך חובה חסר בשדות:", preview)
        self.assertTrue("TRDAT" in preview or "LTIME" in preview)

        reasons = intake_failure_reasons(missing_value_issues)
        self.assertIn("TRDAT", reasons)

    def test_summarize_groups_counts_by_field(self) -> None:
        issues = [
            ValidationIssue(
                row_number=1,
                column_name="TRDAT",
                message="ערך חובה חסר בשדה TRDAT (עמודה במקור: Last Logon Date)",
            ),
            ValidationIssue(
                row_number=2,
                column_name="TRDAT",
                message="ערך חובה חסר בשדה TRDAT (עמודה במקור: Last Logon Date)",
            ),
            ValidationIssue(
                row_number=3,
                column_name="LTIME",
                message="ערך חובה חסר בשדה LTIME (עמודה במקור: Last Logon Time)",
            ),
            ValidationIssue(
                row_number=0,
                column_name="UFLAG",
                message="עמודת חובה חסרה: UFLAG",
            ),
        ]
        preview = summarize_intake_issues(issues)
        self.assertIn("TRDAT/Last Logon Date (2)", preview)
        self.assertIn("LTIME/Last Logon Time (1)", preview)
        self.assertIn("עמודת חובה חסרה: UFLAG (1)", preview)

    def test_missing_column_message_includes_tech_name(self) -> None:
        rows = [
            {
                "User Name": "X",
                "User Lock Status": "0",
                "Last Logon Date": "2026-01-01",
                "__source_file": "usr02.xlsx",
            }
        ]
        # Force a required column that is absent from the file headers.
        result = ValidationEngine(
            required_columns=["BNAME", "UFLAG", "TRDAT", "SECURITY_POLICY"]
        ).validate(rows, source_name="USR02")
        missing_cols = [
            issue for issue in result.issues if "עמודת חובה חסרה" in issue.message
        ]
        self.assertTrue(
            any("SECURITY_POLICY" in issue.message for issue in missing_cols),
            msg=str([issue.message for issue in missing_cols]),
        )


if __name__ == "__main__":
    unittest.main()
