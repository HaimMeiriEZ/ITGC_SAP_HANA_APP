from typing import Any

from src.models.validation_result import ValidationIssue, ValidationResult
from src.validators.spec_rules import (
    build_control_44_issues,
    build_profile_issues,
    build_strong_profile_issues,
    detect_validation_profile,
    filter_required_value_columns,
    get_column_aliases,
    matches_column_alias,
    normalize_name,
    should_enforce_required_value,
)


class ValidationEngine:
    def __init__(self, required_columns: list[str] | None = None) -> None:
        self.required_columns = required_columns or []
        self.authorized_users: set[str] = set()
        # When None the built-in STRONG_PERMISSION_PROFILES list is used.
        # When set (even to an empty list) it overrides the defaults.
        self.strong_profiles_override: list[str] | None = None

    def set_authorized_users(self, authorized_users: list[str]) -> None:
        self.authorized_users = {
            str(user).strip().upper()
            for user in authorized_users
            if str(user).strip()
        }

    def set_strong_profiles(self, strong_profiles: list[str] | None) -> None:
        if strong_profiles is None:
            self.strong_profiles_override = None
            return
        self.strong_profiles_override = [
            str(value).strip()
            for value in strong_profiles
            if str(value).strip()
        ]

    def run_all(
        self,
        data_map: dict[str, list[dict[str, Any]]],
        source_name: str | None = None,
    ) -> ValidationResult:
        """Run validation with full source mapping, prepared for cross-source controls."""
        all_rows: list[dict[str, Any]] = [
            row
            for rows in data_map.values()
            for row in rows
        ]
        return self.validate(all_rows, source_name=source_name)

    def validate(self, rows: list[dict[str, Any]], source_name: str | None = None) -> ValidationResult:
        issues: list[ValidationIssue] = []
        available_columns = {
            normalize_name(column)
            for row in rows[:1]
            for column in row.keys()
            if not str(column).startswith("__")
        }
        detected_profile = detect_validation_profile(source_name, rows)
        required_value_columns = filter_required_value_columns(detected_profile, self.required_columns)
        required_column_aliases = {
            column: get_column_aliases(column)
            for column in required_value_columns
        }

        for column, aliases in required_column_aliases.items():
            if not any(alias in available_columns for alias in aliases):
                issues.append(
                    ValidationIssue(
                        row_number=0,
                        column_name=column,
                        message=f"עמודת חובה חסרה: {column}",
                    )
                )

        present_required_columns = [
            column for column, aliases in required_column_aliases.items() if any(alias in available_columns for alias in aliases)
        ]

        for row_number, row in enumerate(rows, start=1):
            original_keys_by_normalized = {
                normalize_name(key): str(key)
                for key in row.keys()
                if not str(key).startswith("__")
            }
            normalized_row = {
                normalize_name(key): value
                for key, value in row.items()
                if not str(key).startswith("__")
            }
            for column in present_required_columns:
                value = None
                matched_source_header: str | None = None
                for candidate in required_column_aliases[column]:
                    if candidate not in normalized_row:
                        continue
                    candidate_value = normalized_row.get(candidate)
                    if matched_source_header is None:
                        matched_source_header = original_keys_by_normalized.get(candidate)
                    if candidate_value is None:
                        if value is None:
                            value = candidate_value
                        continue
                    if isinstance(candidate_value, str) and not candidate_value.strip():
                        if value is None:
                            value = candidate_value
                        continue
                    value = candidate_value
                    break
                if (value is None or (isinstance(value, str) and not value.strip())) and should_enforce_required_value(
                    detected_profile,
                    row,
                    column,
                ):
                    if matched_source_header and normalize_name(matched_source_header) != normalize_name(column):
                        message = (
                            f"ערך חובה חסר בשדה {column} "
                            f"(עמודה במקור: {matched_source_header})"
                        )
                    else:
                        message = f"ערך חובה חסר בשדה {column}"
                    issues.append(
                        ValidationIssue(
                            row_number=row_number,
                            column_name=column,
                            message=message,
                            source_file=str(row.get("__source_file", "")),
                        )
                    )

        for issue in build_profile_issues(detected_profile, rows):
            if issue.row_number > 0 and issue.row_number <= len(rows):
                issue.source_file = str(rows[issue.row_number - 1].get("__source_file", ""))
            issues.append(issue)

        issues.extend(
            build_control_44_issues(
                detected_profile,
                rows,
                self.authorized_users,
            )
        )
        issues.extend(
            build_strong_profile_issues(
                detected_profile,
                rows,
                strong_profiles_override=self.strong_profiles_override,
            )
        )

        return ValidationResult(rows=rows, issues=issues, detected_profile=detected_profile)
