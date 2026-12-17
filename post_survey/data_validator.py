"""Local validation for participant data and optional Pre-Survey matching."""

from __future__ import annotations

import re
import math
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import urlparse

from config import (
    AI_TOOL_OPTIONS,
    COLUMNS,
    ITERATION_OPTIONS,
    OPTIONAL_EMPTY_MARKERS,
    OPTIONAL_COLUMNS,
    PROOF_LINK_COLUMNS,
    RATING_RANGES,
    TOOLS_USED_OPTIONS,
    TOOLS,
    PREVIOUS_USE_OPTIONS,
    USABILITY_OPTIONS,
    YEAR_OPTIONS,
)

EMAIL_RE = re.compile(
    r"^[A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?"
    r"(?:\.[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?)+$",
    re.IGNORECASE,
)
PLACEHOLDER_RE = re.compile(r"(paste_|example\.invalid|your[_ -]|insert[_ -]|placeholder)", re.I)


@dataclass
class ValidationReport:
    errors: list[str] = field(default_factory=list)
    missing_proof: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def valid(self) -> bool:
        return not self.errors and not self.missing_proof


def normalize_email(value: Any) -> str:
    return _text(value).strip().casefold()


def normalize_phone(value: Any) -> str:
    """Return a single +91 country code and ten-digit Indian mobile number."""
    raw = str(value or "").strip()
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("0091") and len(digits) == 14:
        digits = digits[4:]
    elif digits.startswith("91") and len(digits) == 12:
        digits = digits[2:]
    if len(digits) != 10 or digits[0] not in "6789":
        raise ValueError("Phone number must be a valid 10-digit Indian mobile number.")
    return f"+91{digits}"


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    if type(value).__name__ in {"NAType", "NaTType"}:
        return ""
    return str(value)


def _is_valid_url(value: str) -> bool:
    if not value or PLACEHOLDER_RE.search(value):
        return False
    parsed = urlparse(value.strip())
    return parsed.scheme in {"http", "https"} and bool(parsed.netloc)


def _follow_up_count(value: str) -> int:
    candidates = [line.strip() for line in re.split(r"[\r\n|]+", value) if line.strip()]
    return len(candidates)


def validate_participant(row: dict[str, Any]) -> ValidationReport:
    report = ValidationReport()
    missing_columns = [column for column in COLUMNS if column not in row]
    if missing_columns:
        report.errors.append("Missing input columns: " + ", ".join(missing_columns))
        return report

    for column in COLUMNS:
        value = _text(row.get(column))
        if column in OPTIONAL_COLUMNS:
            if (
                column == "nano_banana_followup_prompts"
                and value.strip().casefold() not in OPTIONAL_EMPTY_MARKERS
            ):
                if not 2 <= _follow_up_count(value) <= 5:
                    report.errors.append(
                        "nano_banana_followup_prompts must contain 2 to 5 prompts when provided."
                    )
            continue
        if not value.strip():
            if column in PROOF_LINK_COLUMNS:
                report.missing_proof.append(f"Missing proof link: {column}")
            else:
                report.errors.append(f"Missing required field: {column}")

    email = _text(row.get("email")).strip()
    if email and not EMAIL_RE.fullmatch(email):
        report.errors.append("email is not a valid email address.")
    phone = _text(row.get("phone_number")).strip()
    if phone:
        try:
            row["phone_number"] = normalize_phone(phone)
        except ValueError as exc:
            report.errors.append(str(exc))

    year = _text(row.get("year_of_study")).strip()
    if year and year not in YEAR_OPTIONS:
        report.errors.append(f"year_of_study must be one of: {', '.join(YEAR_OPTIONS)}.")

    for column in ("used_nano_banana_before", "used_lyria_before"):
        value = _text(row.get(column)).strip()
        if value and value not in PREVIOUS_USE_OPTIONS:
            report.errors.append(
                f"{column} must be one of: {', '.join(PREVIOUS_USE_OPTIONS)}."
            )

    for column in ("nano_banana_iterations", "lyria_iterations"):
        value = _text(row.get(column)).strip()
        if value and value not in ITERATION_OPTIONS:
            report.errors.append(
                f"{column} must be one of: {', '.join(ITERATION_OPTIONS)}."
            )

    for column in (
        "nano_banana_first_output_usability",
        "lyria_first_output_usability",
    ):
        value = _text(row.get(column)).strip()
        if value and value not in USABILITY_OPTIONS:
            report.errors.append(
                f"{column} must be one of: {', '.join(USABILITY_OPTIONS)}."
            )

    for column, (minimum, maximum) in RATING_RANGES.items():
        value = _text(row.get(column)).strip()
        if value:
            try:
                number = int(float(value))
                if float(value) != number:
                    raise ValueError
                if not minimum <= number <= maximum:
                    raise ValueError
            except ValueError:
                report.errors.append(f"{column} must be an integer from {minimum} to {maximum}.")

    for column, tool in TOOLS.items():
        answer = _text(row.get(column)).strip()
        if answer and answer not in {
            "Very positive", "Somewhat positive", "Somewhat negative", "Very negative",
        }:
            report.errors.append(f"{column} has an unavailable perception response.")

    preferred = _text(row.get("preferred_ai_tool")).strip()
    if preferred and preferred not in AI_TOOL_OPTIONS:
        report.errors.append("preferred_ai_tool must be one of: " + ", ".join(AI_TOOL_OPTIONS) + ".")

    tools_used = _text(row.get("tools_used")).strip()
    if tools_used:
        selections = [item.strip() for item in tools_used.split("|")]
        if any(not item for item in selections):
            report.errors.append("tools_used must separate each selected option with |.")
        elif len(set(selections)) != len(selections):
            report.errors.append("tools_used cannot contain duplicate selections.")
        elif any(item not in TOOLS_USED_OPTIONS for item in selections):
            report.errors.append(
                "tools_used must contain available options: "
                + ", ".join(TOOLS_USED_OPTIONS)
                + "."
            )
        elif "None" in selections and len(selections) > 1:
            report.errors.append("'None' cannot be combined with other tools_used options.")

    links: list[tuple[str, str]] = []
    for column in PROOF_LINK_COLUMNS:
        value = _text(row.get(column)).strip()
        if value and not _is_valid_url(value):
            report.missing_proof.append(f"Invalid or placeholder proof link: {column}")
        elif value:
            links.append((column, value.rstrip("/").casefold()))
    if len({link for _, link in links}) != len(links):
        report.warnings.append("This participant reuses the same URL for multiple proof fields.")

    authorization = _text(row.get("submission_authorized")).strip().casefold()
    if authorization not in {"yes", "no"}:
        report.errors.append("submission_authorized must be Yes or No.")
    return report


def duplicate_records(
    rows: Iterable[dict[str, Any]],
) -> tuple[dict[str, list[int]], dict[str, list[int]]]:
    """Return duplicate email and proof URL values mapped to 1-based row serials."""
    email_rows: dict[str, list[int]] = {}
    link_rows: dict[str, list[int]] = {}
    for serial, row in enumerate(rows, start=1):
        email = normalize_email(row.get("email"))
        if email:
            email_rows.setdefault(email, []).append(serial)
        for column in PROOF_LINK_COLUMNS:
            value = _text(row.get(column)).strip()
            if _is_valid_url(value):
                link_rows.setdefault(value.rstrip("/").casefold(), []).append(serial)
    return (
        {value: indexes for value, indexes in email_rows.items() if len(indexes) > 1},
        {
            value: sorted(set(indexes))
            for value, indexes in link_rows.items()
            if len(set(indexes)) > 1
        },
    )


def load_pre_survey_matches(path: Path) -> dict[str, str]:
    """Read email and status from Pre-Survey results using supported header names."""
    matches: dict[str, str] = {}
    try:
        import pandas as pd
    except (ImportError, OSError):
        from openpyxl import load_workbook

        workbook = load_workbook(path, read_only=True, data_only=True)
        sheet = workbook.active
        headers = [cell.value for cell in sheet[1]]
        email_column = next(
            (column for column in ("Gmail ID", "Email", "email") if column in headers),
            None,
        )
        status_column = next(
            (column for column in ("Status", "Submission Status") if column in headers),
            None,
        )
        if email_column is None or status_column is None:
            raise ValueError("Pre-Survey results need an email column and a status column.")
        for values in sheet.iter_rows(min_row=2, values_only=True):
            email = normalize_email(values[headers.index(email_column)])
            status = str(values[headers.index(status_column)] or "").strip().upper()
            if email:
                matches[email] = status
        workbook.close()
        return matches

    frame = pd.read_excel(path, dtype=object, engine="openpyxl")
    email_column = next((column for column in ("Gmail ID", "Email", "email") if column in frame.columns), None)
    status_column = next((column for column in ("Status", "Submission Status") if column in frame.columns), None)
    if email_column is None or status_column is None:
        raise ValueError("Pre-Survey results need an email column and a status column.")
    for _, record in frame.iterrows():
        email = normalize_email(record[email_column])
        status = str(record[status_column]).strip().upper()
        if email:
            matches[email] = status
    return matches
