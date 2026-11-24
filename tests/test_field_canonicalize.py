"""Post-intake field canonicalize: descriptive headers → technical overlay."""

from __future__ import annotations

import unittest
from datetime import date

from src.readers.field_canonicalize import (
    canonicalize_row_for_profile,
    canonicalize_rows_for_profile,
)
from src.reporting.working_paper_report import _detect_key_columns, _row_value
from src.services.user_preview_service import parse_user_preview_date
from src.validators.spec_rules import get_row_field_value


def _is_active_in_period(row: dict, period_start: date, period_end: date) -> bool:
    """Mirror of desktop active-period check using alias-aware field access."""
    last_login = parse_user_preview_date(get_row_field_value(row, "TRDAT"))
    if last_login is not None and period_start <= last_login.date() <= period_end:
        return True
    gltgv = parse_user_preview_date(get_row_field_value(row, "GLTGV"))
    gltgb = parse_user_preview_date(get_row_field_value(row, "GLTGB"))
    if gltgv is None and gltgb is None:
        return False
    valid_from = gltgv.date() if gltgv is not None else date.min
    valid_to = gltgb.date() if gltgb is not None else date.max
    return valid_from <= period_end and valid_to >= period_start


class FieldCanonicalizeTests(unittest.TestCase):
    def test_usr02_descriptive_overlay(self) -> None:
        row = {
            "Cl.": "100",
            "User Name": "NEUSER",
            "Creation Date of User Master": "2026-03-15",
            "Last Logon Date": "2026-06-01",
            "User Lock Status": "0",
            "User Type": "A",
        }
        canon = canonicalize_row_for_profile(row, "USR02")
        self.assertEqual(canon["BNAME"], "NEUSER")
        self.assertEqual(canon["MANDT"], "100")
        self.assertEqual(canon["ERDAT"], "2026-03-15")
        self.assertEqual(canon["TRDAT"], "2026-06-01")
        self.assertEqual(canon["UFLAG"], "0")
        # Original headers preserved
        self.assertEqual(canon["User Name"], "NEUSER")

    def test_agr1251_descriptive_overlay(self) -> None:
        row = {
            "Client": "100",
            "Role": "Z_ROLE",
            "Object": "S_TCODE",
            "Field name": "TCD",
            "Authorization value": "SU01",
            "Authorization value__2": "",
        }
        canon = canonicalize_row_for_profile(row, "AGR_1251")
        self.assertEqual(canon["AGR_NAME"], "Z_ROLE")
        self.assertEqual(canon["OBJECT"], "S_TCODE")
        self.assertEqual(canon["FIELD"], "TCD")
        self.assertEqual(canon["LOW"], "SU01")
        # Blank Authorization value__2 stays without forcing empty HIGH key.
        self.assertNotIn("HIGH", canon)

        with_high = canonicalize_row_for_profile(
            {**row, "Authorization value__2": "ZZ"},
            "AGR_1251",
        )
        self.assertEqual(with_high["HIGH"], "ZZ")

    def test_agr_users_valid_from_maps_to_from_dat_not_gltgv(self) -> None:
        row = {
            "Role": "Z_ROLE",
            "User Name": "ALONR",
            "Start date": "2026-01-10",
            "End date": "9999-12-31",
        }
        canon = canonicalize_row_for_profile(row, "AGR_USERS")
        self.assertEqual(canon["UNAME"], "ALONR")
        self.assertEqual(canon["FROM_DAT"], "2026-01-10")
        self.assertEqual(canon["TO_DAT"], "9999-12-31")
        self.assertNotIn("GLTGV", canon)

    def test_batch_canonicalize(self) -> None:
        rows = canonicalize_rows_for_profile(
            [{"User Name": "A", "Cl.": "110"}],
            "USR02",
        )
        self.assertEqual(rows[0]["BNAME"], "A")
        self.assertEqual(rows[0]["MANDT"], "110")

    def test_active_period_with_descriptive_trdat(self) -> None:
        row = canonicalize_row_for_profile(
            {
                "User Name": "ACTIVE1",
                "Last Logon Date": "2026-05-20",
            },
            "USR02",
        )
        self.assertTrue(
            _is_active_in_period(row, date(2026, 1, 1), date(2026, 12, 31))
        )
        self.assertFalse(
            _is_active_in_period(row, date(2025, 1, 1), date(2025, 12, 31))
        )

    def test_working_paper_row_value_uses_aliases(self) -> None:
        row = {"Creation Date of User Master": "2026-01-02", "User Name": "X"}
        self.assertEqual(_row_value(row, "ERDAT"), "2026-01-02")
        self.assertEqual(_row_value(row, "BNAME"), "X")

    def test_detect_key_columns_descriptive(self) -> None:
        cols = ["Cl.", "User Name", "Last Logon Date"]
        keys = _detect_key_columns("USR02", cols)
        self.assertEqual(keys, ["User Name"])


if __name__ == "__main__":
    unittest.main()
