"""SQLite-backed processing history and Excel result export."""

from __future__ import annotations

import sqlite3
from copy import copy
from pathlib import Path
from typing import Any

from config import DATABASE_PATH, RESULTS_PATH, RESULT_COLUMNS


class SubmissionStore:
    def __init__(self, path: Path = DATABASE_PATH) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        self.connection = sqlite3.connect(path)
        self.connection.row_factory = sqlite3.Row
        self.connection.execute(
            """
            CREATE TABLE IF NOT EXISTS submissions (
                record_key TEXT PRIMARY KEY,
                serial_number INTEGER NOT NULL,
                excel_row_number INTEGER NOT NULL,
                email TEXT NOT NULL,
                status TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                result_json TEXT NOT NULL
            )
            """
        )
        self.connection.execute(
            "CREATE INDEX IF NOT EXISTS submissions_email_idx ON submissions(email)"
        )
        self.connection.commit()

    def close(self) -> None:
        self.connection.close()

    def status_for_email(self, email: str) -> set[str]:
        rows = self.connection.execute(
            "SELECT status FROM submissions WHERE lower(email) = lower(?)",
            (email.strip(),),
        ).fetchall()
        return {str(row["status"]).upper() for row in rows}

    def save(self, record_key: str, result: dict[str, Any]) -> None:
        import json

        self.connection.execute(
            """
            INSERT INTO submissions (
                record_key, serial_number, excel_row_number, email,
                status, updated_at, result_json
            ) VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(record_key) DO UPDATE SET
                serial_number = excluded.serial_number,
                excel_row_number = excluded.excel_row_number,
                email = excluded.email,
                status = excluded.status,
                updated_at = excluded.updated_at,
                result_json = excluded.result_json
            """,
            (
                record_key,
                int(result["Serial Number"]),
                int(result["Excel Row Number"]),
                str(result["Email"]),
                str(result["Submission Status"]),
                str(result["Submission Timestamp"]),
                json.dumps(result, ensure_ascii=False),
            ),
        )
        self.connection.commit()

    def records(self) -> list[dict[str, Any]]:
        import json

        rows = self.connection.execute(
            "SELECT result_json FROM submissions ORDER BY excel_row_number, serial_number"
        ).fetchall()
        return [json.loads(row["result_json"]) for row in rows]

    def __enter__(self) -> "SubmissionStore":
        return self

    def __exit__(self, exc_type, exc_value, traceback) -> None:
        self.close()


def export_results(
    store: SubmissionStore,
    path: Path = RESULTS_PATH,
) -> None:
    from openpyxl import Workbook
    from openpyxl import load_workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import PatternFill

    path.parent.mkdir(parents=True, exist_ok=True)
    result_rows = store.records()
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Results"
    sheet.append(list(RESULT_COLUMNS))
    for result in result_rows:
        sheet.append([result.get(column, "") for column in RESULT_COLUMNS])
    workbook.save(path)
    workbook = load_workbook(path)
    sheet = workbook.active
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    widths = {
        "A": 14, "B": 16, "C": 24, "D": 32, "E": 23, "F": 20,
        "G": 22, "H": 24, "I": 52, "J": 12, "K": 26, "L": 42, "M": 20,
    }
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    for row in sheet.iter_rows():
        for cell in row:
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            alignment.vertical = "top"
            cell.alignment = alignment
    header = {cell.value: cell.column for cell in sheet[1]}
    status_column = header["Submission Status"]
    status_letter = sheet.cell(1, status_column).column_letter
    fills = {
        "SUCCESS": "C6EFCE",
        "FAILED": "FFC7CE",
        "SKIPPED": "FFEB9C",
        "MANUAL REVIEW": "F4B183",
        "PREVIEWED": "DDEBF7",
        "DUPLICATE": "FFEB9C",
        "EMAIL MISMATCH": "F4B183",
        "MISSING PROOF": "F4B183",
        "INVALID DATA": "FFC7CE",
        "CONFIRMATION UNKNOWN": "F4B183",
    }
    for status, color in fills.items():
        sheet.conditional_formatting.add(
            f"A2:{sheet.cell(sheet.max_row, len(RESULT_COLUMNS)).coordinate}",
            FormulaRule(
                formula=[f'${status_letter}2="{status}"'],
                fill=PatternFill("solid", fgColor=color),
            ),
        )
    workbook.save(path)


def write_email_mismatch_report(rows: list[dict[str, Any]], path: Path) -> None:
    from openpyxl import Workbook

    columns = ["Excel Row Number", "Full Name", "Email", "Pre-Survey Match Status", "Details"]
    filtered = [row for row in rows if row.get("Pre-Survey Match Status") not in {"MATCHED", "UNVERIFIED"}]
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Email Mismatches"
    sheet.append(columns)
    for result in filtered:
        sheet.append([result.get(column, "") for column in columns])
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    workbook.save(path)
