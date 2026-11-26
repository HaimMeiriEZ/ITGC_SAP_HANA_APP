"""Unit tests for locked-user finding scope (audit-period TRDAT rule)."""

from __future__ import annotations

import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

from PySide6.QtWidgets import QApplication

from src.ui.desktop_app import ValidationDesktopApp


def get_qt_app() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


class LockedUserFindingScopeTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        get_qt_app()

    def setUp(self) -> None:
        self._temp = TemporaryDirectory()
        self.window = ValidationDesktopApp(base_dir=Path(self._temp.name))

    def tearDown(self) -> None:
        self.window.close()
        self._temp.cleanup()

    def test_unlocked_user_always_in_scope(self) -> None:
        attrs = {"STATUS": "פעיל", "USTYP": "A", "TRDAT": "-", "UFLAG": "0"}
        self.assertTrue(
            self.window._is_user_finding_in_scope(attrs, date(2026, 1, 1), date(2026, 12, 31))
        )

    def test_locked_without_trdat_out_of_scope(self) -> None:
        attrs = {"STATUS": "נעול", "USTYP": "B", "TRDAT": "-", "UFLAG": "64"}
        self.assertFalse(
            self.window._is_user_finding_in_scope(attrs, date(2026, 1, 1), date(2026, 12, 31))
        )

    def test_locked_trdat_outside_period_out_of_scope(self) -> None:
        attrs = {"STATUS": "נעול", "USTYP": "S", "TRDAT": "20250115", "UFLAG": "64"}
        self.assertFalse(
            self.window._is_user_finding_in_scope(attrs, date(2026, 1, 1), date(2026, 12, 31))
        )

    def test_locked_trdat_inside_period_in_scope(self) -> None:
        attrs = {"STATUS": "נעול", "USTYP": "A", "TRDAT": "20260601", "UFLAG": "64"}
        self.assertTrue(
            self.window._is_user_finding_in_scope(attrs, date(2026, 1, 1), date(2026, 12, 31))
        )

    def test_unknown_usr02_user_not_filtered(self) -> None:
        attrs = {"STATUS": "-", "USTYP": "-", "TRDAT": "-", "UFLAG": ""}
        self.assertTrue(
            self.window._is_user_finding_in_scope(attrs, date(2026, 1, 1), date(2026, 12, 31))
        )


if __name__ == "__main__":
    unittest.main()
