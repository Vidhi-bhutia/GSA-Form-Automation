#!/usr/bin/env python3
"""Preview, validate or explicitly submit authorized Post-Survey responses."""

from __future__ import annotations

import argparse
import logging
import math
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

from rich.console import Console
from rich.progress import BarColumn, Progress, SpinnerColumn, TextColumn, TimeElapsedColumn

from config import (
    BASE_DIR,
    COLUMNS,
    DATABASE_PATH,
    INPUT_PATH,
    LOG_DIR,
    MISMATCH_REPORT_PATH,
    Settings,
    ConfigurationError,
    load_settings,
)
from data_validator import (
    duplicate_records,
    load_pre_survey_matches,
    normalize_email,
    validate_participant,
)
from form_handler import (
    FormError,
    ManualReviewRequired,
    SubmissionUncertain,
    fill_form,
    inspect_form,
    open_participant_context,
)
from tracking import SubmissionStore, export_results, write_email_mismatch_report

CONSOLE = Console()
def _arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Standalone Gemini Product Trial Participant Feedback automation."
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--validate", action="store_true", help="Validate the workbook without opening a browser.")
    mode.add_argument("--inspect", action="store_true", help="Inspect form title and accessible controls.")
    mode.add_argument("--submit", action="store_true", help="Submit only explicitly authorized valid rows.")
    parser.add_argument("--limit", type=int, help="Process at most this many eligible rows.")
    parser.add_argument("--start-row", type=int, help="Start at this Excel row number (template data starts at row 3).")
    parser.add_argument("--resume", action="store_true", help="Resume an interrupted authorized submission run.")
    parser.add_argument(
        "--retry-failed",
        action="store_true",
        help="Retry FAILED records only; confirmation-uncertain records are never retried.",
    )
    args = parser.parse_args()
    if args.limit is not None and args.limit < 1:
        parser.error("--limit must be a positive integer.")
    if args.start_row is not None and args.start_row < 3:
        parser.error("--start-row must be 3 or greater (rows 1-2 are the template headers).")
    if (args.resume or args.retry_failed) and not args.submit:
        parser.error("--resume and --retry-failed must be used with --submit.")
    return args


def _logging() -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=LOG_DIR / "post_survey.log",
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        encoding="utf-8",
        force=True,
    )


def _string_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def read_students(path: Path = INPUT_PATH) -> list[dict[str, Any]]:
    if not path.exists():
        raise FileNotFoundError(f"Input workbook not found: {path}")
    try:
        import pandas as pd
    except (ImportError, OSError) as exc:
        logging.warning("Pandas could not load; reading workbook through OpenPyXL: %s", type(exc).__name__)
        from openpyxl import load_workbook

        workbook = load_workbook(path, read_only=True, data_only=True)
        if "Students" not in workbook.sheetnames:
            raise ValueError("Input workbook has no Students worksheet.")
        sheet = workbook["Students"]
        headers = [cell.value for cell in sheet[2]]
        missing_columns = [column for column in COLUMNS if column not in headers]
        if missing_columns:
            raise ValueError("Missing required columns: " + ", ".join(missing_columns))
        indexes = {column: headers.index(column) for column in COLUMNS}
        rows = []
        for values in sheet.iter_rows(min_row=3, values_only=True):
            row = {column: _string_value(values[indexes[column]]) for column in COLUMNS}
            if any(value.strip() for value in row.values()):
                rows.append(row)
        workbook.close()
        return rows
    frame = pd.read_excel(
        path, sheet_name="Students", header=1, dtype=object,
        keep_default_na=False, engine="openpyxl",
    )
    missing_columns = [column for column in COLUMNS if column not in frame.columns]
    if missing_columns:
        raise ValueError("Missing required columns: " + ", ".join(missing_columns))
    rows = []
    for _, series in frame.iterrows():
        row = {column: _string_value(series[column]) for column in COLUMNS}
        if any(value.strip() for value in row.values()):
            rows.append(row)
    return rows


def _pre_survey_statuses(path: Path | None) -> dict[str, str] | None:
    if path is None:
        return None
    if not path.exists():
        raise FileNotFoundError(f"Configured Pre-Survey result file does not exist: {path}")
    return load_pre_survey_matches(path)


def _match_status(email: str, statuses: dict[str, str] | None) -> tuple[str, str]:
    if statuses is None:
        return "UNVERIFIED", "Pre-Survey results path is not configured."
    normalized = normalize_email(email)
    if normalized not in statuses:
        return "UNMATCHED", "Email address was not found in Pre-Survey results."
    status = statuses[normalized]
    if status == "SUCCESS":
        return "MATCHED", ""
    return "INCOMPLETE", f"Pre-Survey status is {status or 'unknown'}."


def _result(
    serial: int,
    excel_row: int,
    participant: dict[str, Any],
    match_status: str,
    validation_status: str,
    submission_status: str,
    failed_section: str = "",
    error: str = "",
    retry_count: int = 0,
    confirmation: str = "",
    duration: float = 0.0,
) -> dict[str, Any]:
    return {
        "Serial Number": serial,
        "Excel Row Number": excel_row,
        "Full Name": participant.get("full_name", ""),
        "Email": participant.get("email", ""),
        "Pre-Survey Match Status": match_status,
        "Validation Status": validation_status,
        "Submission Status": submission_status,
        "Failed Section": failed_section,
        "Error Description": error,
        "Retry Count": retry_count,
        "Submission Timestamp": datetime.now().astimezone().isoformat(timespec="seconds"),
        "Confirmation Message": confirmation,
        "Execution Duration": round(duration, 2),
    }


def _preflight(
    rows: list[dict[str, Any]],
    pre_statuses: dict[str, str] | None,
) -> tuple[list[dict[str, Any]], dict[str, list[int]], dict[str, list[int]]]:
    duplicates, duplicate_links = duplicate_records(rows)
    duplicate_email_rows = {row for indexes in duplicates.values() for row in indexes}
    shared_link_rows = {row for indexes in duplicate_links.values() for row in indexes}
    output: list[dict[str, Any]] = []
    for serial, participant in enumerate(rows, start=1):
        report = validate_participant(participant)
        match_status, match_error = _match_status(participant.get("email", ""), pre_statuses)
        output.append({
            "serial": serial,
            "excel_row": serial + 2,
            "participant": participant,
            "report": report,
            "match_status": match_status,
            "match_error": match_error,
            "is_duplicate": serial in duplicate_email_rows,
            "shared_link": serial in shared_link_rows,
        })
    return output, duplicates, duplicate_links


def _emit_validation(entries: list[dict[str, Any]], duplicates: dict[str, list[int]]) -> int:
    failures = 0
    for entry in entries:
        report = entry["report"]
        serial = entry["serial"]
        if entry["is_duplicate"]:
            CONSOLE.print(f"[{serial}] DUPLICATE — email appears on multiple rows.")
            failures += 1
        elif report.missing_proof:
            CONSOLE.print(f"[{serial}] MISSING PROOF — {'; '.join(report.missing_proof)}")
            failures += 1
        elif report.errors:
            CONSOLE.print(f"[{serial}] INVALID DATA — {'; '.join(report.errors)}")
            failures += 1
        elif entry["shared_link"]:
            CONSOLE.print(f"[{serial}] MANUAL REVIEW — proof link is shared with another row.")
            failures += 1
        elif entry["match_status"] in {"UNMATCHED", "INCOMPLETE"}:
            CONSOLE.print(f"[{serial}] EMAIL MISMATCH — {entry['match_error']}")
            failures += 1
        else:
            if entry["match_status"] == "UNVERIFIED":
                CONSOLE.print(f"[{serial}] VALID — Pre-Survey email match UNVERIFIED.")
            else:
                CONSOLE.print(f"[{serial}] VALID.")
    CONSOLE.print(f"Duplicate email values found: {len(duplicates)}")
    return failures


def _write_mismatch_report(entries: list[dict[str, Any]], path: Path) -> None:
    rows = []
    for entry in entries:
        if entry["match_status"] not in {"MATCHED", "UNVERIFIED"}:
            rows.append({
                "Excel Row Number": entry["excel_row"],
                "Full Name": entry["participant"].get("full_name", ""),
                "Email": entry["participant"].get("email", ""),
                "Pre-Survey Match Status": entry["match_status"],
                "Details": entry["match_error"],
            })
    write_email_mismatch_report(rows, path)


def _safe_failure(
    exc: Exception,
    participant: dict[str, Any] | None = None,
) -> tuple[str, str]:
    if isinstance(exc, ManualReviewRequired):
        status = "MANUAL REVIEW"
    elif isinstance(exc, SubmissionUncertain):
        status = "CONFIRMATION UNKNOWN"
    else:
        status = "FAILED"
    message = str(exc).replace("\r", " ").replace("\n", " ").strip()
    for key in ("full_name", "email", "phone_number"):
        private_value = str((participant or {}).get(key, "")).strip()
        if private_value:
            message = re.sub(re.escape(private_value), "[redacted]", message, flags=re.IGNORECASE)
    return status, (message[:250] if message else type(exc).__name__)


def _process_participant(
    browser,
    participant: dict[str, Any],
    settings: Settings,
    submit: bool,
) -> tuple[str, str, int, str, float]:
    started = time.monotonic()
    last_error = "Unknown browser error."
    for attempt in range(settings.max_retries):
        context = None
        try:
            context = open_participant_context(browser)
            page = context.new_page()
            outcome = fill_form(
                page=page,
                answers=participant,
                common={
                    "ambassador_name": settings.ambassador_name,
                    "ambassador_email": settings.ambassador_email,
                    "ambassador_gid": settings.ambassador_gid,
                },
                url=settings.post_survey_url,
                timeout_ms=settings.timeout_ms,
                submit=submit,
                interactive_manual_review=not settings.headless,
            )
            return outcome.status, "", attempt, outcome.confirmation, time.monotonic() - started
        except (SubmissionUncertain, ManualReviewRequired) as exc:
            status, last_error = _safe_failure(exc)
            return status, last_error, attempt, "", time.monotonic() - started
        except Exception as exc:
            status, last_error = _safe_failure(exc, participant)
            logging.warning("Form attempt %d failed (%s).", attempt + 1, last_error)
            if attempt + 1 >= settings.max_retries:
                return status, last_error, attempt, "", time.monotonic() - started
        finally:
            if context is not None:
                try:
                    context.close()
                except Exception:
                    logging.warning("Could not close the participant browser context cleanly.")
    return "FAILED", last_error, settings.max_retries - 1, "", time.monotonic() - started


def _inspect(settings: Settings) -> int:
    from playwright.sync_api import sync_playwright

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=settings.headless)
        try:
            page = browser.new_page()
            descriptions = inspect_form(page, settings.post_survey_url, settings.timeout_ms)
            CONSOLE.print(f"Form title verified: {FORM_TITLE}")
            for description in descriptions:
                CONSOLE.print(description)
        finally:
            browser.close()
    return 0


def _validation_status(entry: dict[str, Any]) -> tuple[str, str]:
    report = entry["report"]
    if entry["is_duplicate"]:
        return "DUPLICATE", "Email appears in more than one input row."
    if report.missing_proof:
        return "MISSING PROOF", "; ".join(report.missing_proof + report.errors)
    if report.errors:
        return "INVALID DATA", "; ".join(report.errors)
    if entry["shared_link"]:
        return "MANUAL REVIEW", "Proof link is shared with another participant."
    if entry["match_status"] in {"UNMATCHED", "INCOMPLETE"}:
        return "EMAIL MISMATCH", entry["match_error"]
    return "", ""


def _should_skip_prior(
    statuses: set[str],
    args: argparse.Namespace,
) -> bool:
    if statuses.intersection({"SUCCESS", "CONFIRMATION UNKNOWN", "MANUAL REVIEW"}):
        return True
    if args.retry_failed:
        return "FAILED" not in statuses
    if args.resume:
        return "FAILED" not in statuses
    if "FAILED" in statuses:
        return True
    return False


def _summary(
    results: list[dict[str, Any]],
    elapsed: float,
    total_participants: int | None = None,
) -> None:
    statuses = [row["Submission Status"] for row in results]
    counts = {status: statuses.count(status) for status in set(statuses)}
    CONSOLE.print("\n[bold]Run summary[/bold]")
    CONSOLE.print(f"Total Participants: {total_participants if total_participants is not None else len(results)}")
    CONSOLE.print(f"Successfully Submitted: {counts.get('SUCCESS', 0)}")
    CONSOLE.print(f"Failed: {counts.get('FAILED', 0) + counts.get('INVALID DATA', 0)}")
    CONSOLE.print(f"Skipped: {counts.get('SKIPPED', 0)}")
    CONSOLE.print(f"Duplicate Records: {counts.get('DUPLICATE', 0)}")
    CONSOLE.print(f"Email Mismatches: {counts.get('EMAIL MISMATCH', 0)}")
    CONSOLE.print(f"Missing Proof: {counts.get('MISSING PROOF', 0)}")
    CONSOLE.print(f"Pending Manual Review: {counts.get('MANUAL REVIEW', 0) + counts.get('CONFIRMATION UNKNOWN', 0)}")
    CONSOLE.print(f"Total Execution Time: {elapsed:.1f} seconds")


def run() -> int:
    args = _arguments()
    started = time.monotonic()
    _logging()
    try:
        if args.inspect:
            return _inspect(load_settings(require_ambassador=False))
        rows = read_students()
        if args.validate:
            if not rows:
                CONSOLE.print("[yellow]No participant data rows found in the Students sheet.[/yellow]")
                return 1
            from dotenv import load_dotenv

            load_dotenv(BASE_DIR / ".env")
            pre_survey_path = os.getenv("PRE_SURVEY_RESULTS_PATH", "").strip()
            pre_statuses = _pre_survey_statuses(
                Path(pre_survey_path).expanduser()
                if pre_survey_path
                else None
            )
            entries, duplicates, _ = _preflight(rows, pre_statuses)
            errors = _emit_validation(entries, duplicates)
            if pre_statuses is not None:
                _write_mismatch_report(entries, MISMATCH_REPORT_PATH)
                CONSOLE.print(f"Email mismatch report: {MISMATCH_REPORT_PATH.name}")
            CONSOLE.print(f"Validation completed in {time.monotonic() - started:.1f}s.")
            return 1 if errors else 0

        settings = load_settings()
        if not args.submit:
            CONSOLE.print("[bold]GEMINI POST-SURVEY AUTOMATION — PREVIEW MODE[/bold]")
        if args.resume and not args.submit:
            raise ConfigurationError("--resume requires --submit.")
        if args.retry_failed and not args.submit:
            raise ConfigurationError("--retry-failed requires --submit.")
        pre_statuses = _pre_survey_statuses(settings.pre_survey_results_path)
        entries, _, duplicate_links = _preflight(rows, pre_statuses)
        if settings.pre_survey_results_path is not None:
            _write_mismatch_report(entries, MISMATCH_REPORT_PATH)
        if duplicate_links:
            logging.warning("Duplicate proof URLs detected; affected records require manual review.")
        if args.start_row is not None:
            entries = [entry for entry in entries if entry["excel_row"] >= args.start_row]
        initial_total = len(entries)
        existing_rows = []
        with SubmissionStore(DATABASE_PATH) as store:
            eligible = []
            for entry in entries:
                match_status = entry["match_status"]
                validation_status, validation_error = _validation_status(entry)
                participant = entry["participant"]
                email = normalize_email(participant.get("email"))
                prior = store.status_for_email(email) if email else set()
                if validation_status:
                    status = validation_status
                    result = _result(
                        entry["serial"], entry["excel_row"], participant,
                        match_status, validation_status, status,
                        failed_section="Preflight", error=validation_error,
                    )
                    store.save(f"{entry['excel_row']}:{email}", result)
                    export_results(store)
                    existing_rows.append(result)
                    continue
                if str(participant.get("submission_authorized", "")).strip().casefold() != "yes":
                    result = _result(
                        entry["serial"], entry["excel_row"], participant,
                        match_status, "VALID", "SKIPPED",
                        failed_section="Authorization",
                        error="Submission not authorized.",
                    )
                    store.save(f"{entry['excel_row']}:{email}", result)
                    export_results(store)
                    existing_rows.append(result)
                    continue
                if _should_skip_prior(prior, args):
                    result = _result(
                        entry["serial"], entry["excel_row"], participant,
                        match_status, "VALID", "SKIPPED",
                        failed_section="Duplicate prevention",
                        error="A previous submission is already recorded; use --retry-failed only for confirmed failures.",
                    )
                    store.save(f"{entry['excel_row']}:{email}", result)
                    export_results(store)
                    existing_rows.append(result)
                    continue
                eligible.append(entry)

            if args.limit is not None:
                eligible = eligible[:args.limit]
            CONSOLE.print(
                f"Total Participants: {initial_total} | Eligible: {len(eligible)} | "
                f"Mode: {'SUBMIT' if args.submit else 'PREVIEW'}"
            )
            if not eligible:
                _summary(existing_rows or store.records(), time.monotonic() - started, len(rows))
                return 0

            from playwright.sync_api import sync_playwright

            with sync_playwright() as playwright:
                browser = playwright.chromium.launch(headless=settings.headless)
                try:
                    with Progress(
                        SpinnerColumn(),
                        TextColumn("[progress.description]{task.description}"),
                        BarColumn(),
                        TextColumn("{task.completed}/{task.total}"),
                        TimeElapsedColumn(),
                        console=CONSOLE,
                    ) as progress:
                        task = progress.add_task("Processing participants", total=len(eligible))
                        for entry in eligible:
                            serial = entry["serial"]
                            participant = entry["participant"]
                            progress.update(task, description=f"Processing row {entry['excel_row']}")
                            CONSOLE.print(f"\n[{serial}/{len(rows)}] Processing participant")
                            if entry["match_status"] == "UNVERIFIED":
                                logging.info("Pre-Survey match was not checked because no results file was configured.")
                            status, error, retries, confirmation, duration = _process_participant(
                                browser, participant, settings, submit=args.submit
                            )
                            result = _result(
                                serial,
                                entry["excel_row"],
                                participant,
                                entry["match_status"],
                                "VALID",
                                status,
                                failed_section="Form completion" if error else "",
                                error=error,
                                retry_count=retries,
                                confirmation=confirmation,
                                duration=duration,
                            )
                            store.save(f"{entry['excel_row']}:{normalize_email(participant.get('email'))}", result)
                            export_results(store)
                            existing_rows.append(result)
                            logging.info("Excel row %s completed with status %s.", entry["excel_row"], status)
                            CONSOLE.print(f"[{serial}/{len(rows)}] {status}" + (f" — {error}" if error else ""))
                            progress.advance(task)
                            if status in {"CONFIRMATION UNKNOWN", "MANUAL REVIEW"}:
                                logging.warning("Stopped after a non-retryable manual-review outcome.")
                                break
                finally:
                    browser.close()
        _summary(existing_rows, time.monotonic() - started, len(rows))
        return 0
    except (ConfigurationError, FileNotFoundError, ValueError) as exc:
        logging.error("%s", str(exc))
        CONSOLE.print(f"[red]Error:[/red] {exc}")
        return 2
    except Exception as exc:
        logging.exception("Post-Survey automation stopped.")
        CONSOLE.print(f"[red]Automation stopped:[/red] {str(exc)[:240]}")
        return 3


if __name__ == "__main__":
    raise SystemExit(run())
