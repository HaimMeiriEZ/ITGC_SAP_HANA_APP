"""Joiners creation-date resolution must honor descriptive USR02 headers."""

from __future__ import annotations

import unittest
from datetime import date

from src.services.user_preview_service import parse_user_preview_date
from src.validators.spec_rules import (
    get_column_aliases,
    get_row_field_value,
    matches_column_alias,
    normalize_name,
    resolve_user_creation_date_raw,
)


class JoinersCreationDateAliasTests(unittest.TestCase):
    def test_erdat_alias_covers_creation_date_of_user_master(self) -> None:
        aliases = set(get_column_aliases("ERDAT"))
        self.assertIn("CREATION DATE OF USER MASTER", aliases)
        columns = {normalize_name("Creation Date of User Master")}
        self.assertTrue(matches_column_alias(columns, "ERDAT"))

    def test_get_row_field_value_reads_descriptive_erdat(self) -> None:
        row = {
            "Cl.": "100",
            "User Name": "NEUSER",
            "Creation Date of User Master": "3/15/2026",
            "User valid from": "01/01/2020",
        }
        self.assertEqual(get_row_field_value(row, "ERDAT"), "3/15/2026")
        self.assertEqual(get_row_field_value(row, "BNAME"), "NEUSER")

    def test_resolve_prefers_erdat_over_gltgv(self) -> None:
        row = {
            "Creation Date of User Master": "2026-03-15",
            "Valid From": "2020-01-01",
        }
        field, raw = resolve_user_creation_date_raw(row)
        self.assertEqual(field, "ERDAT")
        self.assertEqual(raw, "2026-03-15")
        parsed = parse_user_preview_date(raw)
        self.assertIsNotNone(parsed)
        assert parsed is not None
        self.assertEqual(parsed.date(), date(2026, 3, 15))

    def test_resolve_falls_back_to_gltgv_alias(self) -> None:
        row = {"User Valid From": "2026-02-01"}
        field, raw = resolve_user_creation_date_raw(row)
        self.assertEqual(field, "GLTGV")
        self.assertEqual(raw, "2026-02-01")

    def test_mdy_descriptive_date_parses_in_period(self) -> None:
        row = {"Creation Date of User Master": "8/1/2026"}
        field, raw = resolve_user_creation_date_raw(row)
        self.assertEqual(field, "ERDAT")
        parsed = parse_user_preview_date(raw, prefer="mdy")
        self.assertIsNotNone(parsed)
        assert parsed is not None
        self.assertEqual(parsed.date(), date(2026, 8, 1))


if __name__ == "__main__":
    unittest.main()
