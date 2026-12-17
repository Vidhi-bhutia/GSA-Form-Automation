#!/usr/bin/env python3
"""Preview or submit authorized responses to the Gemini Product Trial pre-survey."""

from __future__ import annotations

import argparse
import json
import logging
import re
import sys
import time
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import pandas as pd
from dotenv import load_dotenv
from playwright.sync_api import (
    Browser,
    Locator,
    Page,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)


BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "students.xlsx"
RESULTS_FILE = BASE_DIR / "results.xlsx"
LOG_FILE = BASE_DIR / "automation.log"
STATE_FILE = BASE_DIR / ".run_state.json"
TITLE = "PRODUCT TRIAL: PRE SURVEY (DECEMBER)"
PERCEPTION_PREFIX = "Perception:"
EMAIL_PATTERN = re.compile(r"^[A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?(?:\.[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?)+$", re.I)
BASE_COLUMNS = [
    "Full Name",
    "Gmail ID",
    "Most Used AI Tool",
    "Usage Frequency",
    "Confidence Rating",
    "Submission Authorized",
]
RESULT_COLUMNS = [
    "Serial Number",
    "Full Name",
    "Gmail ID",
    "Status",
    "Timestamp",
    "Failure Reason",
    "Retry Count",
    "Submission Confirmation",
]
RETRY_LIMIT = 3
MAX_FORM_PAGES = 20

QUESTION_LABELS = {
    "Full Name": ("Full Name",),
    "Gmail ID": ("Your Gmail ID",),
    "Ambassador GID": ("Ambassador's GID",),
    "Ambassador Email": ("Ambassador's Email ID",),
    "Most Used AI Tool": (
        "Among the following, which AI tool do you use most often? Select only one.",
    ),
    "Usage Frequency": ("How frequently do you use AI tools?",),
    "Confidence Rating": (
        "On a scale of 1-5, how confident are you in using AI tools?",
    ),
    "Perception": ("What's your perception of the following tools:",),
}

CONFIRMATION_TEXT = (
    "thanks for completing this form",
    "your response has been recorded",
    "your response has been submitted",
    "response recorded",
    "response submitted",
    "response successfully submitted",
    "thanks for submitting",
    "thank you for submitting",
    "thank you for your submission",
    "thank you for your response",
)
CHALLENGE_TEXT = (
    "captcha",
    "verify you are human",
    "unusual traffic",
    "confirm you're not a robot",
    "sign in to continue",
    "verify your identity",
    "2-step verification",
)
RESUME_TERMINAL_STATUSES = {
    "SUCCESS",
    "SKIPPED",
    "DUPLICATE",
    "INVALID DATA",
    "PREVIEWED",
    "MANUAL REVIEW",
    "CONFIRMATION UNKNOWN",
}


class ConfigurationError(Exception):
    """A required local configuration value is missing or invalid."""


class FormError(Exception):
    """A form could not be safely identified or completed."""


class ManualInterventionRequired(FormError):
    """The form requires a human action such as CAPTCHA or account verification."""


class SubmissionUncertain(FormError):
    """Submission may have happened but confirmation could not be established."""


@dataclass(frozen=True)
class Settings:
    form_url: str
    ambassador_gid: str
    ambassador_email: str
    headless: bool
    timeout_ms: int


def configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[
            logging.FileHandler(LOG_FILE, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
        force=True,
    )


def load_settings() -> Settings:
    load_dotenv(BASE_DIR / ".env", override=True)
    form_url = _env_value("FORM_URL")
    ambassador_gid = _env_value("AMBASSADOR_GID")
    ambassador_email = _env_value("AMBASSADOR_EMAIL")
    headless_raw = _env_value("HEADLESS", default="False")
    timeout_raw = _env_value("TIMEOUT", default="30000")

    parsed_url = urlparse(form_url)
    if parsed_url.scheme not in {"http", "https"} or not parsed_url.netloc:
        raise ConfigurationError("FORM_URL must be a complete http(s) URL.")
    if "PASTE_" in form_url.upper():
        raise ConfigurationError("Replace the FORM_URL placeholder in .env.")
    if "PASTE_" in ambassador_gid.upper():
        raise ConfigurationError("Replace the AMBASSADOR_GID placeholder in .env.")
    if "PASTE_" in ambassador_email.upper():
        raise ConfigurationError("Replace the AMBASSADOR_EMAIL placeholder in .env.")
    if not EMAIL_PATTERN.fullmatch(ambassador_email.strip()):
        raise ConfigurationError("AMBASSADOR_EMAIL is not a valid email address.")
    try:
        timeout_ms = int(timeout_raw)
    except ValueError as exc:
        raise ConfigurationError("TIMEOUT must be an integer in milliseconds.") from exc
    if timeout_ms < 1000:
        raise ConfigurationError("TIMEOUT must be at least 1000 milliseconds.")

    return Settings(
        form_url=form_url,
        ambassador_gid=ambassador_gid.strip(),
        ambassador_email=ambassador_email.strip(),
        headless=_parse_bool(headless_raw, "HEADLESS"),
        timeout_ms=timeout_ms,
    )


def _env_value(name: str, default: str | None = None) -> str:
    import os

    value = os.getenv(name, default)
    if value is None or not value.strip():
        raise ConfigurationError(f"{name} is missing from .env.")
    return value.strip()


def _parse_bool(value: str, name: str) -> bool:
    if value.strip().lower() in {"true", "1", "yes", "y"}:
        return True
    if value.strip().lower() in {"false", "0", "no", "n"}:
        return False
    raise ConfigurationError(f"{name} must be True or False.")


def read_students(path: Path = INPUT_FILE) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"Input workbook not found: {path}")
    try:
        frame = pd.read_excel(path, dtype=object, engine="openpyxl")
    except Exception as exc:
        raise ValueError(f"Could not read the input workbook: {exc}") from exc
    missing_columns = [name for name in BASE_COLUMNS if name not in frame.columns]
    if missing_columns:
        raise ValueError("Missing required columns: " + ", ".join(missing_columns))
    return frame


def _cell_text(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def _authorized(value: Any) -> bool | None:
    normalized = _cell_text(value).lower()
    if normalized in {"true", "yes", "y", "1", "authorized", "approved"}:
        return True
    if normalized in {"false", "no", "n", "0", "not authorized", "unauthorized"}:
        return False
    return None


def validate_participant(row: pd.Series) -> tuple[dict[str, str], list[str]]:
    data = {str(column): _cell_text(value) for column, value in row.items()}
    errors: list[str] = []
    data["Full Name"] = data.get("Full Name", "").strip()
    data["Gmail ID"] = data.get("Gmail ID", "").strip()

    if not data["Full Name"]:
        errors.append("Missing Full Name")
    if not data["Gmail ID"]:
        errors.append("Missing Gmail ID")
    elif not EMAIL_PATTERN.fullmatch(data["Gmail ID"]):
        errors.append("Invalid Gmail ID format")
    for column in ("Most Used AI Tool", "Usage Frequency", "Confidence Rating"):
        if not data.get(column):
            errors.append(f"Missing {column}")
    if data.get("Confidence Rating"):
        try:
            rating = float(data["Confidence Rating"])
            if not rating.is_integer() or not 1 <= rating <= 5:
                errors.append("Confidence Rating must be an integer from 1 to 5")
            else:
                data["Confidence Rating"] = str(int(rating))
        except ValueError:
            errors.append("Confidence Rating must be an integer from 1 to 5")
    if _authorized(row.get("Submission Authorized")) is None:
        errors.append("Submission Authorized must be Yes or No")
    return data, errors


def load_results() -> pd.DataFrame:
    if RESULTS_FILE.exists():
        try:
            previous = pd.read_excel(RESULTS_FILE, dtype=object, engine="openpyxl")
            for column in RESULT_COLUMNS:
                if column not in previous.columns:
                    previous[column] = ""
            return previous[RESULT_COLUMNS]
        except Exception as exc:
            raise ValueError(f"Could not read existing results workbook: {exc}") from exc
    return pd.DataFrame(columns=RESULT_COLUMNS)


def save_result(results: pd.DataFrame, entry: dict[str, Any]) -> pd.DataFrame:
    serial = entry["Serial Number"]
    email_key = _cell_text(entry.get("Gmail ID")).lower()
    match = (
        results["Serial Number"].astype(str).eq(str(serial))
        & results["Gmail ID"].astype(str).str.strip().str.lower().eq(email_key)
    )
    if match.any():
        results.loc[match, RESULT_COLUMNS] = [entry.get(column, "") for column in RESULT_COLUMNS]
    else:
        results = pd.concat([results, pd.DataFrame([entry], columns=RESULT_COLUMNS)], ignore_index=True)
    results.to_excel(RESULTS_FILE, index=False, engine="openpyxl")
    return results


def write_run_mode(mode: str) -> None:
    STATE_FILE.write_text(
        json.dumps({"mode": mode, "updated_at": datetime.now(timezone.utc).isoformat()}, indent=2),
        encoding="utf-8",
    )


def read_run_mode() -> str:
    if not STATE_FILE.exists():
        raise ConfigurationError("No previous run mode exists; start with python pre_survey.py or --submit.")
    try:
        state = json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ConfigurationError("The saved run state is unreadable; start a new run.") from exc
    mode = state.get("mode")
    if mode not in {"preview", "submit"}:
        raise ConfigurationError("The saved run mode is invalid; start a new run.")
    return mode


def _existing_status(results: pd.DataFrame, email: str) -> set[str]:
    matches = results[results["Gmail ID"].astype(str).str.strip().str.lower() == email.lower()]
    return {str(status).strip().upper() for status in matches["Status"] if _cell_text(status)}


def _result_entry(
    serial: int,
    data: dict[str, str],
    status: str,
    reason: str = "",
    retries: int = 0,
    confirmation: str = "",
) -> dict[str, Any]:
    return {
        "Serial Number": serial,
        "Full Name": data.get("Full Name", ""),
        "Gmail ID": data.get("Gmail ID", ""),
        "Status": status,
        "Timestamp": datetime.now().astimezone().isoformat(timespec="seconds"),
        "Failure Reason": reason,
        "Retry Count": retries,
        "Submission Confirmation": confirmation,
    }


def _status_line(serial: int, total: int, status: str, detail: str = "") -> None:
    suffix = f" - {detail}" if detail else ""
    print(f"[{serial}/{total}] {status}{suffix}")


def _question_block(page: Page, labels: tuple[str, ...]) -> Locator | None:
    for label in labels:
        pattern = re.compile(re.escape(label), re.I)
        candidates = page.get_by_role("listitem").filter(has_text=pattern)
        visible: list[Locator] = []
        for index in range(candidates.count()):
            candidate = candidates.nth(index)
            if candidate.is_visible():
                visible.append(candidate)
        if len(visible) == 1:
            return visible[0]
        if len(visible) > 1:
            raise FormError(f"More than one visible form question matches '{label}'.")

        groups = page.get_by_role("group", name=pattern)
        if groups.count() == 1 and groups.first.is_visible():
            return groups.first
        radio_groups = page.get_by_role("radiogroup", name=pattern)
        if radio_groups.count() == 1 and radio_groups.first.is_visible():
            return radio_groups.first
    return None


def _question_control(page: Page, block: Locator, prompt: str) -> Locator:
    for role in ("textbox",):
        controls = block.get_by_role(role)
        if controls.count() == 1:
            return controls.first
    controls = block.locator("input:not([type='hidden']), textarea, [role='textbox']")
    if controls.count() == 1:
        return controls.first
    raise FormError(f"Could not identify a unique answer field for '{prompt}'.")


def _fill_text_question(page: Page, prompt_key: str, value: str) -> bool:
    block = _question_block(page, QUESTION_LABELS[prompt_key])
    if block is None:
        pattern = re.compile(re.escape(QUESTION_LABELS[prompt_key][0]), re.I)
        direct = page.get_by_role("textbox", name=pattern)
        if direct.count() == 1 and direct.first.is_visible():
            direct.first.fill(value, timeout=5000)
            return True
        return False
    control = _question_control(page, block, QUESTION_LABELS[prompt_key][0])
    control.fill(value, timeout=5000)
    return True


def _option_name(option: Locator) -> str:
    return option.evaluate(
        "(element) => element.getAttribute('aria-label') || "
        "element.getAttribute('value') || element.innerText || element.textContent || ''"
    ).strip()


def _radio_options(block: Locator) -> list[tuple[Locator, str]]:
    radios = block.get_by_role("radio")
    options: list[tuple[Locator, str]] = []
    for index in range(radios.count()):
        radio = radios.nth(index)
        options.append((radio, _option_name(radio)))
    return options


def _choose_answer(block: Locator, answer: str, prompt: str) -> None:
    combos = block.get_by_role("combobox")
    if combos.count() == 1:
        combo = combos.first
        try:
            combo.select_option(label=answer, timeout=5000)
            return
        except Exception:
            combo.click(timeout=5000)
            option = block.get_by_role("option", name=answer, exact=True)
            if option.count() != 1:
                raise FormError(f"Recorded answer is not an available option for '{prompt}'.")
            option.click(timeout=5000)
            return

    accessible_match = block.get_by_role("radio", name=answer, exact=True)
    if accessible_match.count() == 1:
        option = accessible_match.first
        if option.evaluate("(element) => element.tagName.toLowerCase() === 'input'"):
            option.check(timeout=5000)
        else:
            option.click(timeout=5000)
        return

    options = _radio_options(block)
    matching = [(locator, name) for locator, name in options if name.strip().casefold() == answer.strip().casefold()]
    if len(matching) == 1:
        matching[0][0].check(timeout=5000) if matching[0][0].evaluate(
            "(element) => element.tagName.toLowerCase() === 'input'"
        ) else matching[0][0].click(timeout=5000)
        return

    labeled = block.get_by_label(answer, exact=True)
    if labeled.count() == 1:
        labeled.check(timeout=5000)
        return
    raise FormError(f"Recorded answer is not a unique available option for '{prompt}'.")


def _fill_choice_question(page: Page, prompt_key: str, answer: str) -> bool:
    block = _question_block(page, QUESTION_LABELS[prompt_key])
    if block is None:
        return False
    if prompt_key == "Confidence Rating":
        _choose_confidence(block, answer)
    else:
        _choose_answer(block, answer, QUESTION_LABELS[prompt_key][0])
    return True


def _choose_confidence(block: Locator, answer: str) -> None:
    options = _radio_options(block)
    if not options:
        raise FormError("Could not inspect the confidence rating scale on the form.")
    labels = [name for _, name in options]
    numeric_options = {
        match.group(1)
        for label in labels
        if (match := re.fullmatch(r"\s*(\d+)\s*", label))
    }
    if numeric_options != {"1", "2", "3", "4", "5"}:
        logging.warning(
            "Confidence question says 1-5, but the available scale is: %s",
            ", ".join(labels),
        )
    accessible_match = block.get_by_role("radio", name=answer, exact=True)
    if accessible_match.count() == 1:
        option = accessible_match.first
        if option.evaluate("(element) => element.tagName.toLowerCase() === 'input'"):
            option.check(timeout=5000)
        else:
            option.click(timeout=5000)
        return
    matching = [
        (locator, label)
        for locator, label in options
        if re.search(rf"(?<!\d){re.escape(answer)}(?!\d)", label)
    ]
    if len(matching) != 1:
        raise FormError(
            f"Confidence rating {answer} was not uniquely available on the form; "
            f"available options: {', '.join(labels)}"
        )
    option = matching[0][0]
    if option.evaluate("(element) => element.tagName.toLowerCase() === 'input'"):
        option.check(timeout=5000)
    else:
        option.click(timeout=5000)


def _perception_column(data: dict[str, str], tool: str) -> tuple[str | None, str]:
    target = tool.strip().casefold()
    columns = [column for column in data if column.casefold().startswith(PERCEPTION_PREFIX.casefold())]
    matching = [
        column
        for column in columns
        if column[len(PERCEPTION_PREFIX):].strip().casefold() == target
    ]
    if len(matching) == 1:
        return matching[0], data[matching[0]]
    return None, ""


def _fill_perception_matrix(page: Page, data: dict[str, str]) -> set[str] | None:
    headings = page.get_by_role(
        "heading",
        name=re.compile(re.escape(QUESTION_LABELS["Perception"][0]), re.I),
    )
    if headings.count() == 0 or not headings.first.is_visible():
        return None
    tables = page.get_by_role("table")
    if tables.count() != 1 or not tables.first.is_visible():
        raise FormError("The perception matrix heading is visible, but its table could not be identified.")
    table = tables.first
    row_headers = table.get_by_role("rowheader")
    rows: set[str] = set()
    if row_headers.count() == 0:
        raise FormError("The perception matrix is visible, but its accessible rows could not be identified.")

    for index in range(row_headers.count()):
        row_header = row_headers.nth(index)
        tool = row_header.inner_text().strip()
        if not tool:
            raise FormError("A perception matrix row has no visible tool name.")
        if tool in rows:
            raise FormError(f"The perception matrix contains a duplicate row: {tool}.")
        column, answer = _perception_column(data, tool)
        if column is None:
            raise FormError(f"Add an Excel column named '{PERCEPTION_PREFIX} {tool}'.")
        if not answer:
            raise FormError(f"Missing perception response for '{tool}'.")
        matrix_row = table.get_by_role("group", name=tool, exact=True)
        if matrix_row.count() != 1:
            raise FormError(f"Could not uniquely identify the matrix row for '{tool}'.")
        radio = matrix_row.get_by_role("radio", name=f"{tool}, {answer}", exact=True)
        if radio.count() != 1:
            raise FormError(f"The recorded perception answer is unavailable for '{tool}'.")
        radio.first.click(timeout=5000)
        rows.add(tool)
    return rows


def _has_challenge(page: Page) -> bool:
    body = page.locator("body").inner_text(timeout=5000).casefold()
    return any(phrase in body for phrase in CHALLENGE_TEXT)


def _check_title(page: Page) -> None:
    body = page.locator("body").inner_text(timeout=5000)
    if TITLE.casefold() not in body.casefold():
        raise FormError(f"Unexpected form: expected title '{TITLE}'.")


def _visible_button(page: Page, names: tuple[str, ...]) -> Locator | None:
    for name in names:
        buttons = page.get_by_role("button", name=re.compile(rf"^{re.escape(name)}$", re.I))
        for index in range(buttons.count()):
            candidate = buttons.nth(index)
            if candidate.is_visible() and candidate.is_enabled():
                return candidate
    return None


def _fill_visible_page(page: Page, data: dict[str, str], settings: Settings) -> tuple[set[str], set[str] | None]:
    filled: set[str] = set()
    text_values = {
        "Full Name": data["Full Name"],
        "Gmail ID": data["Gmail ID"],
        "Ambassador GID": settings.ambassador_gid,
        "Ambassador Email": settings.ambassador_email,
    }
    for key, value in text_values.items():
        if _fill_text_question(page, key, value):
            filled.add(key)

    choice_values = {
        "Most Used AI Tool": data["Most Used AI Tool"],
        "Usage Frequency": data["Usage Frequency"],
        "Confidence Rating": data["Confidence Rating"],
    }
    for key, value in choice_values.items():
        if _fill_choice_question(page, key, value):
            filled.add(key)

    matrix_rows = _fill_perception_matrix(page, data)
    if matrix_rows is not None:
        filled.add("Perception")
    return filled, matrix_rows


def _await_form(page: Page, settings: Settings) -> None:
    page.goto(settings.form_url, wait_until="domcontentloaded", timeout=settings.timeout_ms)
    page.locator("body").wait_for(state="visible", timeout=settings.timeout_ms)
    try:
        page.wait_for_load_state("networkidle", timeout=min(settings.timeout_ms, 5000))
    except PlaywrightTimeoutError:
        pass
    if _has_challenge(page):
        raise ManualInterventionRequired(
            "The form requires CAPTCHA, sign-in, or identity verification."
        )
    _check_title(page)


def fill_form(
    page: Page,
    data: dict[str, str],
    settings: Settings,
    submit: bool,
    already_loaded: bool = False,
) -> tuple[str, str, bool]:
    if not already_loaded:
        _await_form(page, settings)
    else:
        _check_title(page)
    filled_fields: set[str] = set()
    matrix_tools: set[str] = set()
    matrix_seen = False

    for _ in range(MAX_FORM_PAGES):
        if _has_challenge(page):
            raise ManualInterventionRequired(
                "The form requires CAPTCHA, sign-in, or identity verification."
            )
        page_filled, page_matrix = _fill_visible_page(page, data, settings)
        filled_fields.update(page_filled)
        if page_matrix is not None:
            matrix_seen = True
            matrix_tools.update(page_matrix)

        next_button = _visible_button(page, ("Next", "Continue"))
        submit_button = _visible_button(page, ("Submit", "Send"))
        if next_button:
            next_button.click(timeout=5000)
            page.wait_for_load_state("domcontentloaded", timeout=min(settings.timeout_ms, 5000))
            continue

        if submit_button is None:
            raise FormError("No Next or Submit button was found; the form may have changed.")

        required_fields = {
            "Full Name",
            "Gmail ID",
            "Ambassador GID",
            "Ambassador Email",
            "Most Used AI Tool",
            "Usage Frequency",
            "Confidence Rating",
            "Perception",
        }
        missing = sorted(required_fields - filled_fields)
        if missing or not matrix_seen or not matrix_tools:
            detail = ", ".join(missing) if missing else "perception matrix rows"
            raise FormError(f"Required form responses could not be verified: {detail}.")

        confirmation_message = (
            f"Filled {len(filled_fields)} question groups and {len(matrix_tools)} perception rows."
        )
        if not submit:
            return "PREVIEWED", confirmation_message, False

        try:
            submit_button.click(timeout=5000)
            confirmation = page.get_by_text(
                re.compile("|".join(re.escape(text) for text in CONFIRMATION_TEXT), re.I)
            ).first
            confirmation.wait_for(state="visible", timeout=settings.timeout_ms)
        except Exception as exc:
            raise SubmissionUncertain(
                "Submit was activated but a confirmation could not be verified."
            ) from exc
        return "SUCCESS", "Form confirmation message verified.", True

    raise FormError(f"The form exceeded the {MAX_FORM_PAGES}-page safety limit.")


def process_with_retries(
    browser: Browser,
    data: dict[str, str],
    settings: Settings,
    submit: bool,
) -> tuple[str, str, int, str]:
    last_error = "Unknown form error"
    for attempt in range(RETRY_LIMIT):
        page: Page | None = None
        try:
            page = browser.new_page()
            page.set_default_timeout(settings.timeout_ms)
            status, confirmation, _ = fill_form(page, data, settings, submit)
            return status, "", attempt, confirmation
        except ManualInterventionRequired as exc:
            if not settings.headless:
                print(f"Manual action required: {exc}")
                input("Complete the check in the opened browser, then press Enter to continue...")
                try:
                    if page is not None:
                        status, confirmation, _ = fill_form(
                            page, data, settings, submit, already_loaded=True
                        )
                        return status, "", attempt, confirmation
                except SubmissionUncertain as uncertain:
                    return "CONFIRMATION UNKNOWN", str(uncertain), attempt, ""
                except Exception as resumed_exc:
                    last_error = str(resumed_exc)
            else:
                return "MANUAL REVIEW", str(exc), attempt, ""
        except SubmissionUncertain as exc:
            return "CONFIRMATION UNKNOWN", str(exc), attempt, ""
        except Exception as exc:
            last_error = _safe_error(exc, (data.get("Full Name", ""), data.get("Gmail ID", "")))
            if attempt + 1 < RETRY_LIMIT:
                logging.warning("Form attempt %d failed (%s); retrying.", attempt + 1, last_error)
        finally:
            if page is not None:
                try:
                    page.close()
                except Exception:
                    logging.warning("Could not close the participant page cleanly.")
    return "FAILED", last_error, RETRY_LIMIT - 1, ""


def _safe_error(exc: Exception, private_values: tuple[str, ...] = ()) -> str:
    message = str(exc).strip().replace("\r", " ").replace("\n", " ")
    if not message:
        return type(exc).__name__
    for private_value in private_values:
        if private_value:
            message = re.sub(re.escape(private_value), "[redacted]", message, flags=re.I)
    return message[:300]


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Preview or submit authorized Gemini Product Trial pre-survey responses."
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--submit", action="store_true", help="Submit authorized complete responses.")
    mode.add_argument("--resume", action="store_true", help="Resume using the previous run's mode.")
    parser.add_argument("--limit", type=int, help="Process at most this many eligible participants.")
    args = parser.parse_args()
    if args.limit is not None and args.limit < 1:
        parser.error("--limit must be a positive integer.")
    return args


def _summary(total: int, counts: dict[str, int], elapsed: float) -> None:
    print("\nRun summary")
    print(f"Total Records: {total}")
    print(f"Successfully Submitted: {counts.get('SUCCESS', 0)}")
    print(f"Failed: {counts.get('FAILED', 0) + counts.get('INVALID DATA', 0)}")
    print(f"Skipped: {counts.get('SKIPPED', 0)}")
    print(f"Duplicates: {counts.get('DUPLICATE', 0)}")
    print(f"Pending Manual Review: {counts.get('MANUAL REVIEW', 0) + counts.get('CONFIRMATION UNKNOWN', 0)}")
    print(f"Previewed: {counts.get('PREVIEWED', 0)}")
    print(f"Total Execution Time: {elapsed:.1f} seconds")


def run() -> int:
    args = _parse_args()
    started = time.monotonic()
    configure_logging()
    try:
        mode = read_run_mode() if args.resume else ("submit" if args.submit else "preview")
        settings = load_settings()
        students = read_students()
        results = load_results()
        write_run_mode(mode)
    except (ConfigurationError, FileNotFoundError, ValueError) as exc:
        logging.error("%s", exc)
        return 2

    eligible: list[tuple[int, dict[str, str], pd.Series]] = []
    seen_emails: set[str] = set()
    counts: dict[str, int] = {}
    total = len(students)
    processed_eligible = 0

    for index, row in students.iterrows():
        serial = int(index) + 1
        data, validation_errors = validate_participant(row)
        email_key = data.get("Gmail ID", "").lower()
        if validation_errors:
            entry = _result_entry(serial, data, "INVALID DATA", "; ".join(validation_errors))
            results = save_result(results, entry)
            counts["INVALID DATA"] = counts.get("INVALID DATA", 0) + 1
            _status_line(serial, total, "INVALID DATA", "; ".join(validation_errors))
            continue
        if email_key in seen_emails:
            entry = _result_entry(serial, data, "DUPLICATE", "Duplicate Gmail ID in input workbook")
            results = save_result(results, entry)
            counts["DUPLICATE"] = counts.get("DUPLICATE", 0) + 1
            _status_line(serial, total, "DUPLICATE", "Duplicate Gmail ID")
            continue
        seen_emails.add(email_key)
        if _authorized(row.get("Submission Authorized")) is not True:
            entry = _result_entry(serial, data, "SKIPPED", "Submission not authorized")
            results = save_result(results, entry)
            counts["SKIPPED"] = counts.get("SKIPPED", 0) + 1
            _status_line(serial, total, "SKIPPED", "Submission not authorized")
            continue
        previous_statuses = _existing_status(results, email_key)
        if "SUCCESS" in previous_statuses or "CONFIRMATION UNKNOWN" in previous_statuses:
            entry = _result_entry(serial, data, "SKIPPED", "Previously submitted or confirmation uncertain")
            results = save_result(results, entry)
            counts["SKIPPED"] = counts.get("SKIPPED", 0) + 1
            _status_line(serial, total, "SKIPPED", "Previously submitted response")
            continue
        if args.resume and previous_statuses.intersection(RESUME_TERMINAL_STATUSES):
            prior_status = sorted(previous_statuses.intersection(RESUME_TERMINAL_STATUSES))[0]
            _status_line(serial, total, "SKIPPED", f"Already processed ({prior_status})")
            counts["SKIPPED"] = counts.get("SKIPPED", 0) + 1
            continue
        eligible.append((serial, data, row))

    if args.limit is not None:
        eligible = eligible[:args.limit]

    if not eligible:
        _summary(total, counts, time.monotonic() - started)
        return 0

    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=settings.headless)
            try:
                for serial, data, _ in eligible:
                    processed_eligible += 1
                    print(f"\n[{serial}/{total}] Processing record")
                    status, reason, retries, confirmation = process_with_retries(
                        browser, data, settings, submit=(mode == "submit")
                    )
                    entry = _result_entry(serial, data, status, reason, retries, confirmation)
                    results = save_result(results, entry)
                    counts[status] = counts.get(status, 0) + 1
                    _status_line(serial, total, status, reason or confirmation)
                    logging.info("Record %d completed with status %s.", serial, status)
                    if status in {"MANUAL REVIEW", "CONFIRMATION UNKNOWN"}:
                        logging.warning("Processing stopped after record %d for manual review.", serial)
                        break
            finally:
                browser.close()
    except Exception as exc:
        logging.error("Browser workflow stopped: %s", _safe_error(exc))
        if processed_eligible == 0:
            return 3

    _summary(total, counts, time.monotonic() - started)
    return 0


if __name__ == "__main__":
    raise SystemExit(run())
