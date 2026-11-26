"""Generate per-control 'Working Paper' Excel reports.

Each working paper Excel file contains 3 sheets:
1. {control_id} (sanitized) - general details (key-value layout)
2. IPE - metadata table + embedded screenshot images
3. אוכלוסיה נבחנת - raw population with finding highlights
4. ריכוז ממצאים - filtered (relevant) population
"""
from __future__ import annotations

import json
import logging
import re
from pathlib import Path
from typing import Any, Callable, Iterable

_logger = logging.getLogger(__name__)

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.services.company_branding_service import (
    DEFAULT_COMPANY_SHORT_CODE,
    display_control_id,
)
from src.validators.spec_rules import (
    AUDIT_CONTROL_DEFINITIONS,
    CONTROL_REQUIRED_TABLES,
    PROFILE_REQUIRED_TABLES,
    build_test_steps_for_control,
    get_column_aliases,
    get_row_field_value,
    normalize_name,
)

try:
    from src.reporting.excel_ole_embedder import embed_file_in_worksheet
except ImportError:  # pragma: no cover
    embed_file_in_worksheet = None


_HEADER_FILL = PatternFill(start_color="FF305496", end_color="FF305496", fill_type="solid")
_HEADER_FONT = Font(bold=True, color="FFFFFFFF", size=11)
_KEY_FILL = PatternFill(start_color="FFD9E1F2", end_color="FFD9E1F2", fill_type="solid")
_KEY_FONT = Font(bold=True, size=11)
_FINDING_FILL = PatternFill(start_color="FFFFE6E6", end_color="FFFFE6E6", fill_type="solid")
_INITIAL_ASSIGNMENT_FILL = PatternFill(start_color="FFE2EFDA", end_color="FFE2EFDA", fill_type="solid")
_SECTION_FILL = PatternFill(start_color="FF8EA9DB", end_color="FF8EA9DB", fill_type="solid")
_SECTION_FONT = Font(bold=True, color="FFFFFFFF", size=12)
_THIN = Side(border_style="thin", color="FF808080")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_WRAP_RIGHT = Alignment(horizontal="right", vertical="top", wrap_text=True)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _sanitize_sheet_name(name: str) -> str:
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", name).strip()
    if not cleaned:
        cleaned = "Sheet"
    return cleaned[:31]


def _set_rtl(sheet) -> None:
    sheet.sheet_view.rightToLeft = True


def _apply_header(cell) -> None:
    cell.fill = _HEADER_FILL
    cell.font = _HEADER_FONT
    cell.alignment = _CENTER
    cell.border = _BORDER


def _apply_value_cell(cell, *, fill: PatternFill | None = None, font: Font | None = None) -> None:
    cell.alignment = _WRAP_RIGHT
    cell.border = _BORDER
    if fill is not None:
        cell.fill = fill
    if font is not None:
        cell.font = font


def write_control_working_paper(
    *,
    control_id: str,
    summary_record: dict[str, Any],
    detail_rows: list[dict[str, Any]],
    raw_population_rows: list[dict[str, Any]],
    ipe_entries: list[dict[str, Any]],
    work_environment_label: str,
    output_path: Path,
    notes: list[str] | None = None,
    critical_roles: list[str] | None = None,
    raw_population_note: str | None = None,
    privilege_rows: list[dict[str, Any]] | None = None,
    privilege_note: str | None = None,
    privilege_sheet_name: str = "הרשאות משתמשים חדשים",
    strong_profile_detail_rows: list[dict[str, Any]] | None = None,
    strong_profile_note: str | None = None,
    strong_profile_sheet_name: str = "משתמשים עם פרופילים חזקים",
    compensating_control_entry: dict[str, Any] | None = None,
    company_full_name: str | None = None,
    company_short_code: str | None = None,
    company_logo_path: str | None = None,
) -> Path:
    """Build the working-paper workbook and save to *output_path*.

    Parameters
    ----------
    control_id : str
        e.g. "MA2-2_AYALON_6".
    summary_record : dict
        Single row from `audit_summary_records[control_id]`.
    detail_rows : list[dict]
        Rows from `audit_details_by_control[control_id]` (filtered/relevant population).
    raw_population_rows : list[dict]
        Full source rows (e.g. cached AGR_USERS, RSPARAM rows, etc.). May be empty.
    ipe_entries : list[dict]
        IPE evidence records associated with the matching slot, each having
        keys: original_filename, stored_path, control_ids, added_at, id.
    work_environment_label : str
        Current work environment string ("ייצור", "פיתוח", etc.).
    output_path : Path
        Destination .xlsx path.
    privilege_rows : list[dict] | None
        Optional expanded privilege rows for a dedicated sheet (joiners auth).
    privilege_note : str | None
        Optional note shown above the privilege sheet table.
    privilege_sheet_name : str
        Title for the optional privilege sheet.
    strong_profile_detail_rows : list[dict] | None
        Optional MA3-3-style findings for active users with strong profiles.
    strong_profile_note : str | None
        Optional note shown above the strong-profile findings sheet.
    strong_profile_sheet_name : str
        Title for the optional strong-profile sheet.
    company_full_name : str | None
        Audited company full name for overview title.
    company_short_code : str | None
        Short code replacing AYALON in displayed control ids.
    company_logo_path : str | None
        Optional logo image path embedded in overview header.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()

    short_code = company_short_code or DEFAULT_COMPANY_SHORT_CODE
    displayed_control_id = display_control_id(control_id, short_code)

    overview_sheet = workbook.active
    overview_sheet.title = _sanitize_sheet_name(displayed_control_id)
    _write_overview_sheet(
        overview_sheet,
        control_id=control_id,
        summary_record=summary_record,
        detail_rows=detail_rows,
        raw_population_rows=raw_population_rows,
        work_environment_label=work_environment_label,
        notes=notes,
        critical_roles=critical_roles,
        raw_population_note=raw_population_note,
        company_full_name=company_full_name or "",
        company_short_code=short_code,
        company_logo_path=company_logo_path or "",
    )

    ipe_sheet = workbook.create_sheet("IPE")
    _write_ipe_sheet(ipe_sheet, ipe_entries)

    examined_population_sheet = workbook.create_sheet("אוכלוסיה נבחנת")
    _write_examined_population_sheet(
        examined_population_sheet,
        detail_rows,
        raw_population_rows,
        raw_population_note=raw_population_note,
    )

    findings_sheet = workbook.create_sheet("ריכוז ממצאים")
    _write_findings_sheet(findings_sheet, detail_rows)

    if strong_profile_detail_rows is not None or strong_profile_note:
        strong_sheet = workbook.create_sheet(_sanitize_sheet_name(strong_profile_sheet_name))
        findings_start_row = 1
        if strong_profile_note:
            note_cell = strong_sheet.cell(row=1, column=1, value=strong_profile_note)
            note_cell.font = Font(bold=True, color="FFC00000", size=11)
            note_cell.fill = PatternFill(
                start_color="FFFCE4D6", end_color="FFFCE4D6", fill_type="solid"
            )
            note_cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            strong_sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
            strong_sheet.row_dimensions[1].height = 36
            findings_start_row = 3
        if strong_profile_detail_rows:
            _write_findings_sheet(
                strong_sheet,
                strong_profile_detail_rows,
                start_row=findings_start_row,
            )
        else:
            empty_cell = strong_sheet.cell(
                row=findings_start_row,
                column=1,
                value="אין משתמשים פעילים עם פרופילים חזקים.",
            )
            empty_cell.alignment = _WRAP_RIGHT

    if privilege_rows is not None or privilege_note:
        privilege_sheet = workbook.create_sheet(_sanitize_sheet_name(privilege_sheet_name))
        _write_privilege_rows_sheet(
            privilege_sheet,
            privilege_rows or [],
            note=privilege_note,
            title=privilege_sheet_name,
        )

    if compensating_control_entry:
        compensating_sheet = workbook.create_sheet("בקרה מפצה")
        embed_pending = _write_compensating_control_sheet(
            compensating_sheet,
            compensating_control_entry,
            control_id=control_id,
        )

    workbook.save(output_path)

    if compensating_control_entry and embed_pending and embed_file_in_worksheet is not None:
        stored_path = Path(str(compensating_control_entry.get("stored_path", "")))
        if stored_path.exists():
            embedded = embed_file_in_worksheet(
                output_path,
                "בקרה מפצה",
                stored_path,
            )
            if not embedded:
                _append_compensating_embed_failure_note(output_path, compensating_control_entry)

    return output_path


# ---------------------------------------------------------------------------
# Sheet 1: General details (key/value)
# ---------------------------------------------------------------------------

def _write_overview_sheet(
    sheet,
    *,
    control_id: str,
    summary_record: dict[str, Any],
    detail_rows: list[dict[str, Any]],
    raw_population_rows: list[dict[str, Any]],
    work_environment_label: str,
    notes: list[str] | None = None,
    critical_roles: list[str] | None = None,
    raw_population_note: str | None = None,
    company_full_name: str = "",
    company_short_code: str = DEFAULT_COMPANY_SHORT_CODE,
    company_logo_path: str = "",
) -> None:
    _set_rtl(sheet)
    sheet.column_dimensions["A"].width = 26
    sheet.column_dimensions["B"].width = 110

    meta = AUDIT_CONTROL_DEFINITIONS.get(control_id, {}) or {}
    process = meta.get("process", "-") or "-"
    risk_desc = meta.get("risk_description", "-") or "-"
    description = meta.get("description") or summary_record.get("description", "-") or "-"

    # Test steps: prefer CSV override if present, otherwise dynamic template
    test_steps_override = meta.get("test_steps_override", "").strip()
    test_steps = test_steps_override or build_test_steps_for_control(
        control_id, critical_roles=critical_roles
    )

    docs = (
        CONTROL_REQUIRED_TABLES.get(control_id)
        or PROFILE_REQUIRED_TABLES.get(_detect_profile_from_summary(summary_record))
        or "-"
    )

    examined_user_pairs = _distinct_user_pairs(
        raw_population_rows,
        client_columns=("MANDT", "CLIENT"),
        user_columns=("BNAME", "UNAME", "USER", "USER_NAME"),
    )
    finding_user_pairs = _distinct_user_pairs(
        detail_rows,
        client_columns=("client", "MANDT", "CLIENT"),
        user_columns=("user_name", "BNAME", "UNAME", "USER"),
        finding_only=True,
    )

    if examined_user_pairs:
        total = len(examined_user_pairs)
        findings = len(finding_user_pairs)
        pct = (findings / total * 100.0) if total > 0 else 0.0
        summary_text = f"נמצאו {findings} מתוך {total} מקרים שנבדקו ({pct:.1f}%)."
    else:
        total = int(summary_record.get("total_records", 0) or 0)
        findings = int(summary_record.get("finding_records", 0) or 0)
        pct = (findings / total * 100.0) if total > 0 else 0.0
        summary_text = (
            f"נמצאו {findings} ממצאים מתוך {total} רשומות שנבדקו ({pct:.1f}%)."
            if total > 0
            else "לא בוצעה בדיקה / אין רשומות."
        )

    extraction_date = str(summary_record.get("extraction_date", "-") or "-")
    displayed_control_id = display_control_id(control_id, company_short_code)

    rows: list[tuple[str, str]] = [
        ("מספר בקרה", displayed_control_id),
        ("שם מערכת", "SAP HANA Application"),
        ("סביבת מערכת", work_environment_label or "-"),
        ("תאריך הפקה", extraction_date),
        ("תהליך", process),
        ("תיאור הסיכון", risk_desc),
        ("תיאור הבקרה", description),
        ("צעדי טסט", test_steps),
        ("תיעוד נדרש", docs),
        ("סיכום ממצאים", summary_text),
    ]
    cleaned_notes = [str(note).strip() for note in (notes or []) if str(note).strip()]
    if cleaned_notes:
        rows.append(("הערות", "\n".join(cleaned_notes)))

    # Title row — audited company full name when available
    title_text = str(company_full_name or "").strip() or "פרטי הבקרה"
    sheet.cell(row=1, column=1, value=title_text)
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    title_cell = sheet.cell(row=1, column=1)
    title_cell.fill = _SECTION_FILL
    title_cell.font = _SECTION_FONT
    title_cell.alignment = _CENTER
    title_cell.border = _BORDER
    sheet.row_dimensions[1].height = 36

    logo_file = Path(str(company_logo_path or "").strip())
    if logo_file.exists() and logo_file.is_file():
        try:
            img = XLImage(str(logo_file))
            # Keep logo compact in the title band.
            max_height = 40
            if img.height and img.height > max_height:
                ratio = max_height / float(img.height)
                img.height = max_height
                img.width = int(img.width * ratio) if img.width else img.width
            img.anchor = "B1"
            sheet.add_image(img)
        except Exception as exc:  # pragma: no cover - image decode issues
            _logger.warning("Failed embedding company logo in working paper: %s", exc)

    for idx, (key, value) in enumerate(rows, start=2):
        key_cell = sheet.cell(row=idx, column=1, value=key)
        _apply_value_cell(key_cell, fill=_KEY_FILL, font=_KEY_FONT)
        value_cell = sheet.cell(row=idx, column=2, value=value)
        _apply_value_cell(value_cell)
        if key == "צעדי טסט":
            # Force right-to-left reading order on this specific cell value
            # (openpyxl uses readingOrder=2 for RTL).
            value_cell.alignment = Alignment(
                horizontal="right",
                vertical="top",
                wrap_text=True,
                readingOrder=2,
            )
        # Allow tall multiline cells (esp. test steps)
        line_count = max(1, str(value).count("\n") + 1)
        sheet.row_dimensions[idx].height = max(22, min(line_count * 16, 420))

    if raw_population_note:
        note_row = len(rows) + 2  # rows start at idx=2, so last row = 1+len(rows), note goes next
        note_cell = sheet.cell(row=note_row, column=1, value=raw_population_note)
        sheet.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=2)
        note_cell.font = Font(bold=True, color="FFC00000", size=11)
        note_cell.fill = PatternFill(start_color="FFFCE4D6", end_color="FFFCE4D6", fill_type="solid")
        note_cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        sheet.row_dimensions[note_row].height = 28


def _detect_profile_from_summary(summary_record: dict[str, Any]) -> str:
    profile = str(summary_record.get("detected_profile", "") or "").upper()
    if profile:
        return profile
    # Fall back to source_file string hints
    src = str(summary_record.get("source_file", "") or "").upper()
    for key in ("RSPARAM", "TPFET", "USR02", "AGR_1251", "AGR_USERS", "UST04", "USH04", "STMS"):
        if key in src:
            return key
    return ""


# ---------------------------------------------------------------------------
# Sheet 2: IPE
# ---------------------------------------------------------------------------

def _write_ipe_sheet(sheet, ipe_entries: list[dict[str, Any]]) -> None:
    _set_rtl(sheet)
    headers = [
        "#",
        "שם קובץ מקורי",
        "תאריך הפקה",
        "כמות רשומות שנקלטה",
        "תאריך הוספה",
        "תצוגה",
    ]
    for col_idx, header in enumerate(headers, start=1):
        cell = sheet.cell(row=1, column=col_idx, value=header)
        _apply_header(cell)

    sheet.column_dimensions[get_column_letter(1)].width = 5
    sheet.column_dimensions[get_column_letter(2)].width = 38
    sheet.column_dimensions[get_column_letter(3)].width = 18
    sheet.column_dimensions[get_column_letter(4)].width = 22
    sheet.column_dimensions[get_column_letter(5)].width = 22
    sheet.column_dimensions[get_column_letter(6)].width = 55

    if not ipe_entries:
        cell = sheet.cell(row=2, column=1, value="לא נמצאו תיעודי IPE עבור בקרה זו.")
        sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=6)
        _apply_value_cell(cell)
        return

    current_row = 2
    for idx, entry in enumerate(ipe_entries, start=1):
        original = str(entry.get("original_filename", "-"))
        extraction_date = str(entry.get("extraction_date", "-") or "-")
        population_count = entry.get("population_count", "-")
        if isinstance(population_count, (int, float)):
            population_text = f"{int(population_count):,}"
        else:
            population_text = str(population_count or "-")
        added_at = str(entry.get("added_at", "-"))

        for col_idx, value in enumerate(
            [idx, original, extraction_date, population_text, added_at, ""],
            start=1,
        ):
            cell = sheet.cell(row=current_row, column=col_idx, value=value if col_idx != 6 else "")
            _apply_value_cell(cell)

        stored_path = Path(str(entry.get("stored_path", "")))
        image_row_height = 22
        if stored_path.exists() and stored_path.suffix.lower() in {".png", ".jpg", ".jpeg", ".gif", ".bmp"}:
            try:
                img = XLImage(str(stored_path))
                # Scale: cap width at ~420px and height at ~280px
                max_w, max_h = 420, 280
                scale = min(max_w / max(img.width, 1), max_h / max(img.height, 1), 1.0)
                img.width = int(img.width * scale)
                img.height = int(img.height * scale)
                anchor_cell = f"F{current_row}"
                sheet.add_image(img, anchor_cell)
                image_row_height = max(image_row_height, img.height * 0.75 + 8)
            except Exception as exc:
                cell = sheet.cell(
                    row=current_row,
                    column=6,
                    value=f"(נכשלה טעינת תמונה: {original} — {exc})",
                )
                _apply_value_cell(cell)
        else:
            cell = sheet.cell(
                row=current_row,
                column=6,
                value=f"(קובץ לא תמונה / חסר: {stored_path.name})",
            )
            _apply_value_cell(cell)

        sheet.row_dimensions[current_row].height = image_row_height
        current_row += 1


_IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp"}


def _write_compensating_control_sheet(
    sheet,
    entry: dict[str, Any],
    *,
    control_id: str,
) -> bool:
    """Write compensating-control metadata. Returns True when OLE embed is needed after save."""
    _set_rtl(sheet)
    sheet.column_dimensions[get_column_letter(1)].width = 28
    sheet.column_dimensions[get_column_letter(2)].width = 70
    sheet.column_dimensions[get_column_letter(3)].width = 55

    title_cell = sheet.cell(row=1, column=1, value="תיעוד בקרה מפצה")
    title_cell.font = _SECTION_FONT
    title_cell.fill = _SECTION_FILL
    title_cell.alignment = _CENTER
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)

    original_filename = str(entry.get("original_filename", "-") or "-")
    added_at = str(entry.get("added_at", "-") or "-")
    stored_path = Path(str(entry.get("stored_path", "")))

    metadata_rows = [
        ("שם קובץ מקורי", original_filename),
        ("תאריך העלאה", added_at),
    ]

    current_row = 3
    for label, value in metadata_rows:
        key_cell = sheet.cell(row=current_row, column=1, value=label)
        _apply_value_cell(key_cell, fill=_KEY_FILL, font=_KEY_FONT)
        value_cell = sheet.cell(row=current_row, column=2, value=value)
        _apply_value_cell(value_cell)
        sheet.merge_cells(start_row=current_row, start_column=2, end_row=current_row, end_column=3)
        current_row += 1

    current_row += 1
    if not stored_path.exists():
        missing_cell = sheet.cell(row=current_row, column=1, value="קובץ התיעוד לא נמצא בנתיב השמור.")
        sheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=3)
        _apply_value_cell(missing_cell)
        return False

    suffix = stored_path.suffix.lower()
    if suffix in _IMAGE_SUFFIXES:
        preview_header = sheet.cell(row=current_row, column=1, value="תצוגה")
        _apply_value_cell(preview_header, fill=_KEY_FILL, font=_KEY_FONT)
        current_row += 1
        try:
            img = XLImage(str(stored_path))
            max_w, max_h = 520, 360
            scale = min(max_w / max(img.width, 1), max_h / max(img.height, 1), 1.0)
            img.width = int(img.width * scale)
            img.height = int(img.height * scale)
            sheet.add_image(img, f"A{current_row}")
            sheet.row_dimensions[current_row].height = max(22, img.height * 0.75 + 8)
        except Exception as exc:
            error_cell = sheet.cell(row=current_row, column=1, value=f"נכשלה טעינת תמונה: {exc}")
            sheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=3)
            _apply_value_cell(error_cell)
        return False

    embed_label = sheet.cell(row=current_row, column=1, value="קובץ מוטמע")
    _apply_value_cell(embed_label, fill=_KEY_FILL, font=_KEY_FONT)
    pending_cell = sheet.cell(
        row=current_row,
        column=2,
        value="הקובץ יוטמע בתוך נייר העבודה לאחר השמירה.",
    )
    _apply_value_cell(pending_cell)
    sheet.merge_cells(start_row=current_row, start_column=2, end_row=current_row, end_column=3)
    sheet.row_dimensions[current_row + 1].height = 280
    return True


def _append_compensating_embed_failure_note(output_path: Path, entry: dict[str, Any]) -> None:
    """Best-effort note when OLE embedding could not be completed."""
    try:
        from openpyxl import load_workbook

        workbook = load_workbook(output_path)
        if "בקרה מפצה" not in workbook.sheetnames:
            return
        sheet = workbook["בקרה מפצה"]
        filename = str(entry.get("original_filename", "") or "")
        note_cell = sheet.cell(
            row=7,
            column=1,
            value=(
                f"לא ניתן היה להטמיע את הקובץ {filename} בתוך Excel. "
                f"הקובץ המקורי נשמר בנתיב: {entry.get('stored_path', '-')}"
            ),
        )
        sheet.merge_cells(start_row=7, start_column=1, end_row=7, end_column=3)
        _apply_value_cell(note_cell)
        workbook.save(output_path)
    except Exception as exc:
        _logger.warning("Failed to append compensating embed failure note: %s", exc)


# ---------------------------------------------------------------------------
# Sheet 3: Detail (raw + filtered)
# ---------------------------------------------------------------------------

_INTERNAL_KEYS = {"__source_file", "__row_number", "__profile"}


def _ordered_keys(
    rows: Iterable[dict[str, Any]],
    drop_columns: set[str] | None = None,
) -> list[str]:
    seen: list[str] = []
    drop = drop_columns or set()
    for row in rows:
        for k in row.keys():
            if k in _INTERNAL_KEYS:
                continue
            if k in drop:
                continue
            if k not in seen:
                seen.append(k)
    return seen


# ---------------------------------------------------------------------------
# Field-label helpers
# ---------------------------------------------------------------------------

_field_labels_cache: dict[str, dict[str, str]] | None = None


def _field_labels_path() -> Path:
    """Prefer install-root knowledge_base (seeded); fall back to bundled copy."""
    from src.config import get_bundle_root, knowledge_base_dir

    candidates = [
        knowledge_base_dir() / "field_labels.json",
        get_bundle_root() / "data" / "knowledge_base" / "field_labels.json",
        Path(__file__).parent.parent.parent / "data" / "knowledge_base" / "field_labels.json",
    ]
    for path in candidates:
        if path.exists():
            return path
    return candidates[0]


def _load_field_labels(table_name: str) -> dict[str, str]:
    """Return {UPPERCASE_FIELD_CODE: 'English SAP Description'} for *table_name*.

    Loads ``data/knowledge_base/field_labels.json`` on first call and caches the
    result.  Returns an empty dict (no renaming) when the file is absent or the
    table has no entry — callers receive graceful fallback to technical codes.
    """
    global _field_labels_cache
    if _field_labels_cache is None:
        labels_path = _field_labels_path()
        if labels_path.exists():
            try:
                raw = json.loads(labels_path.read_text(encoding="utf-8"))
                _field_labels_cache = {
                    k.upper(): {fk.upper(): fv for fk, fv in v.items()}
                    for k, v in raw.items()
                    if not k.startswith("_") and isinstance(v, dict)
                }
            except Exception as exc:
                _logger.warning("field_labels.json could not be loaded: %s", exc)
                _field_labels_cache = {}
        else:
            _field_labels_cache = {}
    return _field_labels_cache.get(table_name.upper(), {})


def _write_table_block(
    sheet,
    *,
    start_row: int,
    title: str,
    rows: list[dict[str, Any]],
    finding_keys: set[tuple[str, ...]] | None,
    key_columns: list[str] | None,
    use_status_column: bool = False,
    drop_columns: set[str] | None = None,
    row_status_matcher: Callable[[dict[str, Any]], bool] | None = None,
    column_labels: dict[str, str] | None = None,
) -> int:
    """Write a titled table to *sheet* starting at *start_row*. Returns next free row."""
    section_cell = sheet.cell(row=start_row, column=1, value=title)
    section_cell.fill = _SECTION_FILL
    section_cell.font = _SECTION_FONT
    section_cell.alignment = _CENTER
    section_cell.border = _BORDER

    if not rows:
        sheet.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=4)
        empty_cell = sheet.cell(row=start_row + 1, column=1, value="(אין רשומות)")
        sheet.merge_cells(start_row=start_row + 1, start_column=1, end_row=start_row + 1, end_column=4)
        _apply_value_cell(empty_cell)
        return start_row + 3

    columns = _ordered_keys(rows, drop_columns=drop_columns)
    columns_with_status = columns + ["סטטוס"]

    sheet.merge_cells(
        start_row=start_row,
        start_column=1,
        end_row=start_row,
        end_column=len(columns_with_status),
    )

    header_row = start_row + 1
    for col_idx, header in enumerate(columns_with_status, start=1):
        display = (
            column_labels.get(header.upper(), header)
            if column_labels
            else header
        )
        cell = sheet.cell(row=header_row, column=col_idx, value=display)
        _apply_header(cell)
        sheet.column_dimensions[get_column_letter(col_idx)].width = max(
            14, min(40, len(str(display)) + 4)
        )

    for row_offset, row in enumerate(rows, start=header_row + 1):
        if use_status_column:
            is_finding = str(row.get("status", "")).strip() == "עם ממצא"
        elif row_status_matcher is not None:
            is_finding = row_status_matcher(row)
        else:
            is_finding = _row_is_finding(row, finding_keys, key_columns)
        row_fill = _FINDING_FILL if is_finding else None
        for col_idx, key in enumerate(columns, start=1):
            value = row.get(key, "")
            cell = sheet.cell(row=row_offset, column=col_idx, value=_excel_safe(value))
            _apply_value_cell(cell, fill=row_fill)
        status_cell = sheet.cell(
            row=row_offset,
            column=len(columns_with_status),
            value="עם ממצא" if is_finding else "תקין",
        )
        _apply_value_cell(status_cell, fill=row_fill)

    return header_row + len(rows) + 2


def _row_is_finding(
    row: dict[str, Any],
    finding_keys: set[tuple[str, ...]] | None,
    key_columns: list[str] | None,
) -> bool:
    if not finding_keys or not key_columns:
        return False
    try:
        key = tuple(str(row.get(col, "") or "").strip().upper() for col in key_columns)
    except Exception:
        return False
    return key in finding_keys


def _excel_safe(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, (list, tuple, set)):
        return ", ".join(str(v) for v in value)
    if isinstance(value, dict):
        return ", ".join(f"{k}={v}" for k, v in value.items())
    return value


def _build_finding_keys(
    detail_rows: list[dict[str, Any]],
    key_columns: list[str] | None,
) -> set[tuple[str, ...]]:
    if not key_columns:
        return set()
    keys: set[tuple[str, ...]] = set()
    for row in detail_rows:
        if str(row.get("status", "")).strip() != "עם ממצא":
            continue
        # Generic fallback for controls whose detail rows still carry the source
        # row identifier in actual_value (for example parameter name / BNAME).
        actual = str(row.get("actual_value", "") or "").strip().upper()
        if actual:
            keys.add((actual,) * len(key_columns) if len(key_columns) > 1 else (actual,))
    return keys


def _split_profile_values(value: object) -> set[str]:
    return {
        part.strip().upper()
        for part in re.split(r"[,\s]+", str(value or ""))
        if part.strip()
    }


def _row_value(row: dict[str, Any], *column_names: str) -> str:
    return get_row_field_value(row, *column_names)


def _is_valid_identifier(value: str) -> bool:
    normalized = str(value or "").strip()
    return bool(normalized and normalized.lower() not in {"-", "nan", "none"})


def _distinct_user_pairs(
    rows: Iterable[dict[str, Any]],
    *,
    client_columns: tuple[str, ...],
    user_columns: tuple[str, ...],
    finding_only: bool = False,
) -> set[tuple[str, str]]:
    pairs: set[tuple[str, str]] = set()
    for row in rows:
        if finding_only and str(row.get("status", "") or "").strip() != "עם ממצא":
            continue
        client = _row_value(row, *client_columns)
        user_name = _row_value(row, *user_columns)
        if not (_is_valid_identifier(client) and _is_valid_identifier(user_name)):
            continue
        pairs.add((client.strip().upper(), user_name.strip().upper()))
    return pairs


def _build_strong_profile_finding_lookup(
    detail_rows: list[dict[str, Any]],
) -> dict[tuple[str, str], set[str]]:
    lookup: dict[tuple[str, str], set[str]] = {}
    for row in detail_rows:
        if str(row.get("status", "")).strip() != "עם ממצא":
            continue
        control_id = str(row.get("control_id", "") or "").strip()
        if control_id and control_id != "MA3-3_AYALON_14":
            continue
        client = str(row.get("client", "") or "").strip().upper()
        user_name = str(row.get("user_name", "") or "").strip().upper()
        profiles = _split_profile_values(row.get("actual_value", ""))
        if client and user_name and profiles:
            lookup.setdefault((client, user_name), set()).update(profiles)
    return lookup


def _row_matches_strong_profile_finding(
    row: dict[str, Any],
    row_profile: str,
    finding_lookup: dict[tuple[str, str], set[str]],
) -> bool:
    if row_profile not in {"UST04", "USH04"}:
        return False
    client = _row_value(row, "MANDT", "CLIENT").upper()
    user_name = _row_value(row, "BNAME", "UNAME", "USER").upper()
    if not client or not user_name:
        return False
    finding_profiles = finding_lookup.get((client, user_name), set())
    if not finding_profiles:
        return False
    if row_profile == "UST04":
        row_profiles = {_row_value(row, "PROFILE").upper()}
    else:
        row_profiles = _split_profile_values(_row_value(row, "PROFS"))
        row_profiles.update(_split_profile_values(_row_value(row, "MODBE")))
    row_profiles.discard("")
    return bool(row_profiles & finding_profiles)


def _detect_key_columns(profile: str, available_columns: list[str]) -> list[str]:
    """Heuristic: which columns identify a unique row for finding lookup."""
    upper = {normalize_name(c): c for c in available_columns}

    def _first_matching(*technical_names: str) -> list[str]:
        for technical in technical_names:
            for alias in get_column_aliases(technical):
                if alias in upper:
                    return [upper[alias]]
        return []

    if profile in {"RSPARAM", "TPFET"}:
        matched = _first_matching("PARAMETER", "NAME")
        if matched:
            return matched
    if profile in {"USR02", "AGR_USERS"}:
        matched = _first_matching("BNAME", "UNAME")
        if matched:
            return matched
    if profile in {"UST04", "USH04"}:
        matched = _first_matching("BNAME")
        if matched:
            return matched
    if profile == "AGR_1251":
        matched = _first_matching("AGR_NAME")
        if matched:
            return matched
    return []


def _write_examined_population_sheet(
    sheet,
    detail_rows: list[dict[str, Any]],
    raw_population_rows: list[dict[str, Any]],
    *,
    raw_population_note: str | None = None,
) -> None:
    _set_rtl(sheet)

    # Detect a fallback profile (used only for key-column heuristic, not for
    # the per-row "טבלת מקור" column — which is now derived per row).
    profile = ""
    if raw_population_rows:
        profile = str(raw_population_rows[0].get("__profile", "") or "").upper()
        if not profile:
            src = str(raw_population_rows[0].get("__source_file", "") or "").upper()
            for key in ("RSPARAM", "TPFET", "USR02", "AGR_1251", "AGR_USERS", "UST04", "USH04", "STMS"):
                if key in src:
                    profile = key
                    break

    raw_columns = _ordered_keys(raw_population_rows) if raw_population_rows else []
    key_columns = _detect_key_columns(profile, raw_columns)
    finding_keys = _build_finding_keys(detail_rows, key_columns)
    strong_profile_lookup = _build_strong_profile_finding_lookup(detail_rows)

    # For AGR cross-join controls the detail rows carry 'client'/'user_name' to
    # identify findings, while actual_value holds comma-separated role names.
    #
    # For MA1-1 controls the finding is tied to a *specific role* (e.g. the role
    # that grants S_TCODE/PFCG). We build a role-level lookup so that only the
    # row whose AGR_NAME caused the finding is highlighted red — not every row
    # belonging to that user.
    #
    # For MA7-17 / MA5.1-13 the finding is user-centric (periodic review /
    # new-user check), so we fall back to the simpler user-pair lookup which
    # correctly highlights all rows for a finding user.
    _ma1_role_specific = any(
        str(row.get("control_id", "")).startswith("MA1-1")
        for row in detail_rows
        if str(row.get("status", "")).strip() == "עם ממצא"
    )

    # Role-specific lookup: (client, user_name) → set of AGR_NAME values that
    # triggered a finding.  Populated only for MA1-1 controls.
    _finding_client_user_roles: dict[tuple[str, str], set[str]] = {}
    if _ma1_role_specific:
        for _row in detail_rows:
            if str(_row.get("status", "")).strip() != "עם ממצא":
                continue
            _client = str(_row.get("client", "") or "").strip().upper()
            _uname  = str(_row.get("user_name", "") or "").strip().upper()
            if not _client or _client == "-" or not _uname or _uname == "-":
                continue
            _av = str(_row.get("actual_value", "") or "")
            _roles = {r.strip().upper() for r in _av.split(",") if r.strip() and r.strip() != "-"}
            if _roles:
                _finding_client_user_roles.setdefault((_client, _uname), set()).update(_roles)

    # Fallback user-pair lookup used by non-MA1-1 cross-join controls and when
    # the raw row has no AGR_NAME to key on.
    _finding_client_user_pairs: set[tuple[str, str]] = {
        (
            str(row.get("client", "") or "").strip().upper(),
            str(row.get("user_name", "") or "").strip().upper(),
        )
        for row in detail_rows
        if str(row.get("status", "")).strip() == "עם ממצא"
        and str(row.get("user_name", "") or "").strip() not in {"", "-"}
    }

    def _row_profile(row: dict[str, Any]) -> str:
        p = str(row.get("__profile", "") or "").upper()
        if p:
            return p
        src = str(row.get("__source_file", "") or "").upper()
        for key in ("RSPARAM", "TPFET", "USR02", "AGR_1251", "AGR_USERS", "UST04", "USH04", "STMS"):
            if key in src:
                return key
        return profile  # last-resort fallback

    def _raw_status_matcher(row: dict[str, Any]) -> bool:
        # Rows that are themselves detail/finding rows (used as raw_population_rows
        # when the full cross-join population is too large to expand) carry a
        # 'control_id' field – defer to their own pre-computed status value.
        if "control_id" in row:
            return str(row.get("status", "")).strip() == "עם ממצא"

        row_profile = _row_profile(row)
        if strong_profile_lookup and row_profile in {"UST04", "USH04"}:
            return _row_matches_strong_profile_finding(row, row_profile, strong_profile_lookup)

        # Role-specific matching for MA1-1 controls: only highlight the rows
        # whose AGR_NAME directly caused the finding — not all rows for the user.
        if _finding_client_user_roles:
            uname   = _row_value(row, "UNAME", "BNAME", "USER_NAME", "USER").strip().upper()
            agr_name = _row_value(row, "AGR_NAME").strip().upper()
            if uname and uname != "-" and agr_name and agr_name != "-":
                mandt = _row_value(row, "MANDT", "CLIENT").strip().upper()
                if mandt and mandt != "-":
                    user_roles = _finding_client_user_roles.get((mandt, uname))
                else:
                    user_roles = next(
                        (roles for (_, u), roles in _finding_client_user_roles.items() if u == uname),
                        None,
                    )
                if user_roles is not None:
                    # User is a finding user: mark only the specific role rows
                    return agr_name in user_roles
                # User is not a finding user at all
                return False

        # User-level matching for MA7-17 / MA5.1-13 and other cross-join controls.
        if _finding_client_user_pairs:
            uname = _row_value(row, "UNAME", "BNAME", "USER_NAME", "USER").strip().upper()
            if uname and uname != "-":
                mandt = _row_value(row, "MANDT", "CLIENT").strip().upper()
                if mandt and mandt != "-":
                    if (mandt, uname) in _finding_client_user_pairs:
                        return True
                else:
                    # Client absent in raw row: match on user name alone
                    if any(u == uname for _, u in _finding_client_user_pairs):
                        return True

        return _row_is_finding(row, finding_keys, key_columns)

    # Enrich raw rows with per-row source-table name so mixed populations
    # (e.g. UST04 + USH04 merged into one control) display correctly.
    if raw_population_rows:
        enriched_raw: list[dict[str, Any]] = []
        for row in raw_population_rows:
            enriched_raw.append({"טבלת מקור": _row_profile(row), **row})
        raw_for_table = enriched_raw
    else:
        raw_for_table = raw_population_rows

    column_labels = dict(_load_field_labels(profile) if profile else {})
    column_labels.update({
        "STATUS": "סטטוס משתמש",
        "USTYP": "סוג משתמש",
        "TRDAT": "כניסה אחרונה",
    })

    next_row = _write_table_block(
        sheet,
        start_row=1,
        title="אוכלוסייה גולמית - כל הרשומות שנקלטו",
        rows=raw_for_table,
        finding_keys=finding_keys,
        key_columns=key_columns,
        row_status_matcher=_raw_status_matcher,
        column_labels=column_labels or None,
    )

    if raw_population_note:
        note_cell = sheet.cell(row=next_row, column=1, value=raw_population_note)
        sheet.merge_cells(
            start_row=next_row, start_column=1, end_row=next_row, end_column=6
        )
        note_cell.font = Font(bold=True, color="FFC00000", size=11)
        note_cell.fill = PatternFill(start_color="FFFCE4D6", end_color="FFFCE4D6", fill_type="solid")
        note_cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        sheet.row_dimensions[next_row].height = 28
        next_row += 2


def _write_privilege_rows_sheet(
    sheet,
    privilege_rows: list[dict[str, Any]],
    *,
    note: str | None = None,
    title: str = "הרשאות משתמשים חדשים",
) -> None:
    """Write expanded joiners privilege rows (AGR_USERS × AGR_1251)."""
    _set_rtl(sheet)

    preferred_columns = [
        "MANDT",
        "UNAME",
        "STATUS",
        "USTYP",
        "TRDAT",
        "AGR_NAME",
        "FROM_DAT",
        "TO_DAT",
        "OBJECT",
        "FIELD",
        "LOW",
        "HIGH",
        "is_initial_assignment",
        "assignment_source",
    ]
    column_labels = {
        "MANDT": "קליינט",
        "UNAME": "משתמש",
        "STATUS": "סטטוס משתמש",
        "USTYP": "סוג משתמש",
        "TRDAT": "כניסה אחרונה",
        "AGR_NAME": "רול",
        "FROM_DAT": "תאריך התחלה",
        "TO_DAT": "תאריך סיום",
        "OBJECT": "אובייקט",
        "FIELD": "שדה",
        "LOW": "LOW",
        "HIGH": "HIGH",
        "is_initial_assignment": "שיוך ראשוני",
        "assignment_source": "מקור שיוך",
    }

    title_cell = sheet.cell(row=1, column=1, value=title)
    title_cell.font = _SECTION_FONT
    title_cell.fill = _SECTION_FILL
    title_cell.alignment = _CENTER

    next_row = 3
    if note:
        note_cell = sheet.cell(row=next_row, column=1, value=note)
        note_cell.font = Font(bold=True, color="FFC00000", size=11)
        note_cell.fill = PatternFill(start_color="FFFCE4D6", end_color="FFFCE4D6", fill_type="solid")
        note_cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        sheet.merge_cells(start_row=next_row, start_column=1, end_row=next_row, end_column=6)
        sheet.row_dimensions[next_row].height = 36
        next_row += 2

    if not privilege_rows:
        empty_cell = sheet.cell(row=next_row, column=1, value="אין רשומות הרשאה להצגה.")
        empty_cell.alignment = _WRAP_RIGHT
        return

    present_keys = set()
    for row in privilege_rows:
        present_keys.update(str(k) for k in row.keys() if not str(k).startswith("__"))
    columns = [col for col in preferred_columns if col in present_keys]
    for key in sorted(present_keys):
        if key not in columns:
            columns.append(key)

    for col_idx, key in enumerate(columns, start=1):
        display = column_labels.get(key, key)
        cell = sheet.cell(row=next_row, column=col_idx, value=display)
        _apply_header(cell)
        sheet.column_dimensions[get_column_letter(col_idx)].width = max(
            12, min(36, len(str(display)) + 4)
        )
    header_row = next_row

    for row_offset, row in enumerate(privilege_rows, start=header_row + 1):
        is_initial = str(row.get("is_initial_assignment", "")).strip() == "כן"
        row_fill = _INITIAL_ASSIGNMENT_FILL if is_initial else None
        for col_idx, key in enumerate(columns, start=1):
            cell = sheet.cell(
                row=row_offset,
                column=col_idx,
                value=_excel_safe(row.get(key, "")),
            )
            _apply_value_cell(cell, fill=row_fill)


def _write_findings_sheet(
    sheet,
    detail_rows: list[dict[str, Any]],
    *,
    start_row: int = 1,
) -> None:
    _set_rtl(sheet)

    # Enrich detail rows with the authorization-object that triggered the
    # finding (if available) so the table explains *why* each user is flagged.
    # We also drop the verbose "description" column from this table per spec.
    enriched_detail: list[dict[str, Any]] = []
    for row in detail_rows:
        copy = dict(row)
        copy["אובייקט הרשאה"] = row.get("auth_object", "-") or "-"
        copy.pop("auth_object", None)
        enriched_detail.append(copy)

    _write_table_block(
        sheet,
        start_row=start_row,
        title="אוכלוסייה רלוונטית / רשומות לפי כללי הבקרה",
        rows=enriched_detail,
        finding_keys=None,
        key_columns=None,
        use_status_column=True,
        drop_columns={"description"},
        column_labels={
            "STATUS": "סטטוס משתמש",
            "USTYP": "סוג משתמש",
            "TRDAT": "כניסה אחרונה",
        },
    )
