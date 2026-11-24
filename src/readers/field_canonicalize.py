"""Overlay technical SAP field names onto rows after intake (profile-scoped)."""

from __future__ import annotations

from typing import Any, Iterable

from src.validators.spec_rules import (
    PROFILE_STRUCTURE_RULES,
    get_row_field_value,
    normalize_name,
)

# Profile-scoped technical fields to ensure after intake.
# Keep USR02 vs AGR_USERS separate so shared aliases (VALID FROM, USER NAME)
# resolve to the correct technical column per profile.
PROFILE_CANONICAL_FIELDS: dict[str, tuple[str, ...]] = {
    "USR02": (
        "MANDT",
        "BNAME",
        "UFLAG",
        "USTYP",
        "TRDAT",
        "LTIME",
        "GLTGV",
        "GLTGB",
        "ERDAT",
        "PWDINITIAL",
        "PWDCHGDATE",
        "PWDSETDATE",
        "LOCNT",
        "OCOD1",
        "PASSCODE",
        "PWDSALTEDHASH",
        "SECURITY_POLICY",
    ),
    "ADR6_USR21": (
        "MANDT",
        "BNAME",
        "ADDRNUMBER",
        "PERSNUMBER",
        "SMTP_ADDR",
        "NAME_FIRST",
        "NAME_LAST",
        "NAME_TEXTC",
        "COMPANY",
        "DEPARTMENT",
    ),
    "AGR_USERS": (
        "MANDT",
        "AGR_NAME",
        "UNAME",
        "FROM_DAT",
        "TO_DAT",
    ),
    "AGR_1251": (
        "MANDT",
        "AGR_NAME",
        "OBJECT",
        "FIELD",
        "LOW",
        "HIGH",
    ),
    "AGR_1252": (
        "MANDT",
        "AGR_NAME",
        "LOW",
        "HIGH",
    ),
    "AGR_DEFINE": (
        "MANDT",
        "AGR_NAME",
    ),
    "UST04": (
        "MANDT",
        "BNAME",
        "PROFILE",
    ),
    "USH04": (
        "MANDT",
        "BNAME",
        "PROFS",
        "MODDA",
        "MODTI",
        "MODBE",
        "NRPRO",
    ),
    "E070": (
        "TRKORR",
        "AS4USER",
        "AS4DATE",
        "TRFUNCTION",
        "STATUS",
    ),
    "T000": ("MANDT",),
    "STMS": (
        "TRKORR",
        "AS4USER",
        "IMPORT_USER",
        "STATUS",
        "AS4DATE",
    ),
    "RSPARAM": (
        "PARAMETER",
        "VALUE",
    ),
    "TPFET": (
        "PARAMETER",
        "VALUE",
    ),
}


def _fields_from_structure_rules(profile: str) -> list[str]:
    rules = PROFILE_STRUCTURE_RULES.get(profile, {})
    fields: list[str] = []
    for key in ("required_all",):
        for item in rules.get(key, []) or []:
            fields.append(normalize_name(item))
    for group in rules.get("required_one_of", []) or []:
        for item in group:
            fields.append(normalize_name(item))
    for alt in rules.get("alternatives", []) or []:
        for item in alt:
            fields.append(normalize_name(item))
    return fields


def canonical_fields_for_profile(profile: str | None) -> tuple[str, ...]:
    normalized = normalize_name(profile or "")
    if not normalized:
        return ()
    declared = list(PROFILE_CANONICAL_FIELDS.get(normalized, ()))
    for field in _fields_from_structure_rules(normalized):
        if field not in declared:
            declared.append(field)
    return tuple(declared)


def canonicalize_row_for_profile(row: dict[str, Any], profile: str | None) -> dict[str, Any]:
    """Return a copy of *row* with technical keys overlaid when missing."""
    fields = canonical_fields_for_profile(profile)
    if not fields:
        return dict(row)

    out = dict(row)
    for technical in fields:
        existing = out.get(technical)
        if existing is not None and str(existing).strip():
            continue
        # Case-insensitive check for an existing technical key.
        has_technical = False
        for key, value in out.items():
            if str(key).startswith("__"):
                continue
            if normalize_name(key) == technical and value is not None and str(value).strip():
                out[technical] = str(value).strip()
                has_technical = True
                break
        if has_technical:
            continue
        value = get_row_field_value(out, technical)
        if value:
            out[technical] = value
    return out


def canonicalize_rows_for_profile(
    rows: Iterable[dict[str, Any]],
    profile: str | None,
) -> list[dict[str, Any]]:
    """Overlay technical field names onto each row for *profile*."""
    return [canonicalize_row_for_profile(row, profile) for row in rows]
