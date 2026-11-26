"""Audited-company branding helpers (display IDs, short-code validation)."""

from __future__ import annotations

import re
from pathlib import Path

DEFAULT_COMPANY_SHORT_CODE = "AYALON"
_INTERNAL_TENANT_TOKEN = "AYALON"
_SHORT_CODE_RE = re.compile(r"^[A-Z0-9_]{1,32}$")
_CONTROL_ID_TENANT_RE = re.compile(r"(^|_)AYALON(_|$)")

DEFAULT_COMPANY_FULL_NAME = 'איילון חברה לביטוח בע"מ'


def normalize_company_short_code(raw_value: object, *, default: str = DEFAULT_COMPANY_SHORT_CODE) -> str:
    text = str(raw_value or "").strip().upper()
    if not text:
        return default
    return text


def validate_company_short_code(raw_value: object) -> str:
    """Return a normalized short code or raise ``ValueError`` (Hebrew)."""
    normalized = normalize_company_short_code(raw_value, default="")
    if not normalized:
        raise ValueError("יש להזין קיצור חברה (למשל HCSRA).")
    if not _SHORT_CODE_RE.fullmatch(normalized):
        raise ValueError(
            "קיצור החברה חייב להכיל אותיות באנגלית, ספרות או קו תחתון בלבד (עד 32 תווים)."
        )
    return normalized


def display_control_id(
    control_id: str,
    short_code: str | None = None,
) -> str:
    """Replace the internal ``AYALON`` tenant token for display/export only."""
    raw_id = str(control_id or "").strip()
    if not raw_id:
        return ""
    code = normalize_company_short_code(short_code)
    if code == _INTERNAL_TENANT_TOKEN:
        return raw_id
    return _CONTROL_ID_TENANT_RE.sub(lambda match: f"{match.group(1)}{code}{match.group(2)}", raw_id)


def branding_logo_destination(output_dir: Path, source_path: Path) -> Path:
    ext = source_path.suffix.lower() or ".png"
    if ext not in {".png", ".jpg", ".jpeg", ".webp"}:
        ext = ".png"
    branding_dir = Path(output_dir) / "branding"
    branding_dir.mkdir(parents=True, exist_ok=True)
    return branding_dir / f"company_logo{ext}"
