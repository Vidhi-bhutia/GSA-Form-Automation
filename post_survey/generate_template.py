"""Create a formatted Post-Survey workbook without overwriting existing data."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

from config import (
    AI_TOOL_OPTIONS,
    COLUMNS,
    ITERATION_OPTIONS,
    INPUT_PATH,
    PERCEPTION_OPTIONS,
    PREVIOUS_USE_OPTIONS,
    RATING_RANGES,
    RESULTS_PATH,
    RESULT_COLUMNS,
    SECTIONS,
    USABILITY_OPTIONS,
    YEAR_OPTIONS,
)

SECTION_COLORS = {
    "PARTICIPANT DETAILS": "1F4E78",
    "2027 PLAN": "548235",
    "BUILD REFLECTIONS": "BF9000",
    "NANO BANANA AND LYRIA FEEDBACK": "7030A0",
    "AI TOOL PERCEPTION": "C65911",
    "RATINGS": "0070C0",
    "AUTHORIZATION": "404040",
}
EXAMPLE_ROW = {
    "full_name": "Alex Example (FICTIONAL)",
    "email": "alex.example@example.invalid",
    "phone_number": "+919999999999",
    "college_name": "Example University",
    "year_of_study": "2nd year",
    "branch": "Example Studies",
    "state": "Example State",
    "city": "Example City",
    "plan_area": "Learning",
    "motto_2027": "Keep learning",
    "plan_description": "Fictional example only. Replace with participant's own response.",
    "gemini_chat_link": "https://example.invalid/chat",
    "google_doc_link": "https://example.invalid/document",
    "nano_banana_prompt": "Fictional prompt; never submit this example.",
    "nano_banana_generation_link": "https://example.invalid/image",
    "nano_banana_followup_prompts": "Fictional follow-up one\nFictional follow-up two",
    "lyria_prompt": "Fictional motivational music prompt.",
    "lyria_track_link": "https://example.invalid/track",
    "the_win": "Fictional reflection.",
    "the_friction": "Fictional reflection.",
    "the_idea": "Fictional reflection.",
    "tools_used": "Gemini Chat|Lyria",
    "tools_usage_description": "Fictional example only.",
    "used_nano_banana_before": "Never heard of it",
    "used_lyria_before": "Tried it once or twice",
    "nano_banana_first_output_usability": "Worked well right away",
    "lyria_first_output_usability": "Almost there — minor tweaks needed",
    "nano_banana_iterations": "1\u20132",
    "lyria_iterations": "3\u20135",
    "perception_gemini": "Very positive",
    "perception_chatgpt": "Somewhat positive",
    "perception_claude": "Somewhat positive",
    "perception_copilot": "Somewhat negative",
    "perception_meta_ai": "Somewhat positive",
    "perception_perplexity": "Very positive",
    "preferred_ai_tool": "Gemini",
    "gemini_experience_rating": "5",
    "nano_banana_concept_rating": "4",
    "nano_banana_future_usage_rating": "9",
    "submission_authorized": "NO",
}
TOOLS_USED_GUIDANCE = "Select one or more options and separate them with |, e.g. Gemini Chat|Lyria."
ITERATION_GUIDANCE = "Select the recorded range: 1\u20132, 3\u20135, 6\u201310, or 10+."


def _format_sheet(sheet, data_row: int | None = None) -> None:
    sheet.freeze_panes = "A3"
    sheet.sheet_view.showGridLines = False
    sheet.row_dimensions[1].height = 25
    sheet.row_dimensions[2].height = 48
    start = 1
    for section, columns in SECTIONS.items():
        end = start + len(columns) - 1
        sheet.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        section_cell = sheet.cell(1, start, section)
        section_cell.fill = PatternFill("solid", fgColor=SECTION_COLORS[section])
        section_cell.font = Font(bold=True, color="FFFFFF", size=11)
        section_cell.alignment = Alignment(horizontal="center", vertical="center")
        for column_index in range(start, end + 1):
            sheet.cell(1, column_index).fill = PatternFill("solid", fgColor=SECTION_COLORS[section])
            sheet.cell(2, column_index).fill = PatternFill("solid", fgColor=SECTION_COLORS[section])
            header = sheet.cell(2, column_index)
            header.font = Font(bold=True, color="FFFFFF")
            header.alignment = Alignment(wrap_text=True, vertical="center")
            sheet.column_dimensions[get_column_letter(column_index)].width = 28
        start = end + 1
    sheet.auto_filter.ref = f"A2:{get_column_letter(len(COLUMNS))}{max(data_row or 2, 2)}"
    thin_gray = Side(style="thin", color="D9E2F3")
    for row in sheet.iter_rows(min_row=1, max_row=max(data_row or 2, 2), max_col=len(COLUMNS)):
        for cell in row:
            cell.border = Border(bottom=thin_gray)
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True,
                horizontal=cell.alignment.horizontal,
            )
    for column in ("email", "phone_number"):
        index = COLUMNS.index(column) + 1
        for row_number in range(3, max((data_row or 2) + 1, 4)):
            sheet.cell(row_number, index).number_format = "@"
    if data_row:
        for column_index, name in enumerate(COLUMNS, start=1):
            sheet.cell(data_row, column_index).alignment = Alignment(vertical="top", wrap_text=True)
        sheet.auto_filter.ref = f"A2:{get_column_letter(len(COLUMNS))}{data_row}"


def _add_validations(sheet) -> None:
    perception_formula = '"' + ",".join(PERCEPTION_OPTIONS) + '"'
    previous_use_formula = '"' + ",".join(PREVIOUS_USE_OPTIONS) + '"'
    usability_formula = '"' + ",".join(USABILITY_OPTIONS) + '"'
    iteration_formula = '"' + ",".join(ITERATION_OPTIONS) + '"'
    tool_formula = '"' + ",".join(AI_TOOL_OPTIONS) + '"'
    validations = {
        "year_of_study": '"' + ",".join(YEAR_OPTIONS) + '"',
        "used_nano_banana_before": previous_use_formula,
        "used_lyria_before": previous_use_formula,
        "nano_banana_first_output_usability": usability_formula,
        "lyria_first_output_usability": usability_formula,
        "nano_banana_iterations": iteration_formula,
        "lyria_iterations": iteration_formula,
        **{column: perception_formula for column in (
            "perception_gemini", "perception_chatgpt", "perception_claude",
            "perception_copilot", "perception_meta_ai", "perception_perplexity",
        )},
        "preferred_ai_tool": tool_formula,
        "submission_authorized": '"Yes,No"',
    }
    for column, formula in validations.items():
        validation = DataValidation(type="list", formula1=formula, allow_blank=True)
        validation.error = "Select a value from the list."
        validation.errorTitle = "Invalid option"
        sheet.add_data_validation(validation)
        validation.add(f"{get_column_letter(COLUMNS.index(column) + 1)}3:{get_column_letter(COLUMNS.index(column) + 1)}1000")
    for column, maximum in (
        ("gemini_experience_rating", 5),
        ("nano_banana_concept_rating", 5),
        ("nano_banana_future_usage_rating", 10),
    ):
        validation = DataValidation(
            type="whole", operator="between", formula1="1", formula2=str(maximum), allow_blank=True
        )
        sheet.add_data_validation(validation)
        letter = get_column_letter(COLUMNS.index(column) + 1)
        validation.add(f"{letter}3:{letter}1000")


def _instructions_sheet(workbook: Workbook) -> None:
    sheet = workbook.create_sheet("Instructions")
    sheet.sheet_view.showGridLines = False
    sheet.column_dimensions["A"].width = 34
    sheet.column_dimensions["B"].width = 110
    rows = [
        ("GEMINI PRODUCT TRIAL — POST-SURVEY", "Use the Students sheet for real participant submissions."),
        ("Privacy", "Keep this workbook private. Do not send it to untrusted services or commit it to Git."),
        ("Participant entries", "Enter each participant's actual responses only. Do not copy fictional examples as real answers."),
        ("Email matching", "Use the same registered Gmail address as the Pre-Survey. Configure PRE_SURVEY_RESULTS_PATH to check it."),
        ("Phone", "Enter a valid Indian mobile number; 10 digits or a +91-prefixed version are accepted."),
        ("Prior tool use", "Select Never heard of it, Had heard of it but never tried, Tried it once or twice, or Use it regularly."),
        ("Usability", "Select one of the recorded usability phrases from the dropdown."),
        ("Iterations", ITERATION_GUIDANCE),
        ("Proof links", "Provide the participant's own Gemini chat, Google Doc, Nano Banana generation and Lyria track links."),
        ("Prompts", "Keep original prompts, punctuation, and line breaks. If follow-up prompts are supplied, include 2 to 5."),
        ("Tools used", TOOLS_USED_GUIDANCE),
        ("Authorization", "Only set submission_authorized to YES when delegated submission is explicitly permitted."),
        ("Local checks", "The script cannot verify document contents, Google Doc sharing permissions, track duration, or link ownership."),
        ("Checklist", "Confirm the Google Doc contains board title, style, colour palette, motto, track title, genre, hook and lyrics."),
        ("Formatting", "Set the document to Google Sans, size 12; share as Anyone with the link can view."),
        ("Track", "Confirm the Lyria track is 15–30 seconds and all generation links belong to the participant."),
        ("Example sheet", "The Example sheet is fictional and never processed by the automation."),
    ]
    for row_number, (heading, text) in enumerate(rows, start=1):
        sheet.cell(row_number, 1, heading)
        sheet.cell(row_number, 2, text)
        sheet.cell(row_number, 1).font = Font(bold=True, color="FFFFFF")
        sheet.cell(row_number, 1).fill = PatternFill("solid", fgColor="1F4E78")
        sheet.cell(row_number, 2).alignment = Alignment(wrap_text=True, vertical="top")
        sheet.row_dimensions[row_number].height = 32


def generate_template(path: Path = INPUT_PATH, overwrite: bool = False) -> Path:
    if path.exists() and not overwrite:
        try:
            existing = load_workbook(path)
            if "Students" not in existing.sheetnames:
                raise ValueError("Existing workbook has no Students sheet.")
            students_sheet = existing["Students"]
            headers = [cell.value for cell in students_sheet[2]]
            if not set(COLUMNS).issubset(set(headers)):
                raise ValueError("Existing Students sheet headers do not match this template.")
            _refresh_validations(students_sheet)
            if "Example" in existing.sheetnames:
                example_sheet = existing["Example"]
                _refresh_validations(example_sheet)
                legacy_values = {
                    "used_nano_banana_before": "No",
                    "used_lyria_before": "No",
                    "nano_banana_first_output_usability": "Fictional example.",
                    "lyria_first_output_usability": "Fictional example.",
                    "nano_banana_iterations": "2",
                    "lyria_iterations": "3",
                    "tools_used": "Gemini Chat|Nano Banana|Lyria",
                }
                for column, old_value in legacy_values.items():
                    cell = example_sheet.cell(3, COLUMNS.index(column) + 1)
                    if cell.value == old_value:
                        cell.value = EXAMPLE_ROW[column]
                for column, old_value in {
                    "nano_banana_iterations": "1-2",
                    "lyria_iterations": "3-5",
                }.items():
                    cell = example_sheet.cell(3, COLUMNS.index(column) + 1)
                    if cell.value == old_value:
                        cell.value = EXAMPLE_ROW[column]
            if "Instructions" in existing.sheetnames:
                instruction_sheet = existing["Instructions"]
                for row in range(1, instruction_sheet.max_row + 1):
                    if (
                        instruction_sheet.cell(row, 1).value == "Iterations"
                        and instruction_sheet.cell(row, 2).value
                        == "Select the recorded range: 1-2, 3-5, 6-10, or 10+."
                    ):
                        instruction_sheet.cell(row, 2).value = ITERATION_GUIDANCE
                    if (
                        instruction_sheet.cell(row, 1).value == "Tools used"
                        and instruction_sheet.cell(row, 2).value
                        == "Separate multiple tools with |, e.g. Gemini Chat|Nano Banana|Lyria."
                    ):
                        instruction_sheet.cell(row, 2).value = TOOLS_USED_GUIDANCE
            existing.save(path)
            existing.close()
            _ensure_results_workbook()
        except Exception as exc:
            print(
                f"Preserving existing workbook; dropdown refresh failed "
                f"({type(exc).__name__}): {exc}"
            )
            return path
        print(f"Preserved participant values and refreshed dropdowns: {path}")
        return path

    workbook = Workbook()
    students = workbook.active
    students.title = "Students"
    start = 1
    for section, columns in SECTIONS.items():
        end = start + len(columns) - 1
        students.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        students.cell(1, start, section)
        start = end + 1
    for index, column in enumerate(COLUMNS, start=1):
        students.cell(2, index, column)
    _format_sheet(students)
    _add_validations(students)

    example = workbook.create_sheet("Example")
    start = 1
    for section, columns in SECTIONS.items():
        end = start + len(columns) - 1
        example.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        example.cell(1, start, section)
        start = end + 1
    for index, column in enumerate(COLUMNS, start=1):
        example.cell(2, index, column)
    for index, column in enumerate(COLUMNS, start=1):
        example.cell(3, index, EXAMPLE_ROW.get(column, ""))
    _format_sheet(example, data_row=3)
    _add_validations(example)
    example.sheet_properties.tabColor = "F4B183"

    _instructions_sheet(workbook)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    _ensure_results_workbook()
    return path


def _validation_columns() -> set[int]:
    return {
        COLUMNS.index(column) + 1
        for column in (
            "year_of_study", "used_nano_banana_before", "used_lyria_before",
            "nano_banana_first_output_usability", "lyria_first_output_usability",
            "nano_banana_iterations", "lyria_iterations",
            "perception_gemini", "perception_chatgpt", "perception_claude",
            "perception_copilot", "perception_meta_ai", "perception_perplexity",
            "preferred_ai_tool", "submission_authorized",
            *RATING_RANGES.keys(),
        )
    }


def _refresh_validations(sheet) -> None:
    target_columns = _validation_columns()
    existing_rules = list(sheet.data_validations.dataValidation)
    for rule in existing_rules:
        if any(
            cell_range.min_col in target_columns and cell_range.max_row >= 3
            for cell_range in rule.sqref.ranges
        ):
            sheet.data_validations.dataValidation.remove(rule)
    _add_validations(sheet)


def _ensure_results_workbook() -> None:
    if RESULTS_PATH.exists():
        return
    result_book = Workbook()
    result_sheet = result_book.active
    result_sheet.title = "Results"
    result_sheet.append(list(RESULT_COLUMNS))
    for cell in result_sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    result_sheet.freeze_panes = "A2"
    result_sheet.auto_filter.ref = result_sheet.dimensions
    result_book.save(RESULTS_PATH)


if __name__ == "__main__":
    print(f"Template ready: {generate_template()}")
