import unittest
import tempfile
from pathlib import Path

from openpyxl import Workbook
from config import COLUMNS
from data_validator import (
    duplicate_records,
    load_pre_survey_matches,
    normalize_phone,
    validate_participant,
)


def valid_row(email="alex@example.com"):
    row = {column: "sample" for column in COLUMNS}
    row.update({
        "full_name": "Alex Example",
        "email": email,
        "phone_number": "9876543210",
        "year_of_study": "2nd year",
        "used_nano_banana_before": "Use it regularly",
        "used_lyria_before": "Never heard of it",
        "nano_banana_first_output_usability": "Worked well right away",
        "lyria_first_output_usability": "Almost there — minor tweaks needed",
        "nano_banana_iterations": "1\u20132",
        "lyria_iterations": "3\u20135",
        "tools_used": "Gemini Chat|Lyria",
        "nano_banana_followup_prompts": "Prompt one\nPrompt two",
        "perception_gemini": "Very positive",
        "perception_chatgpt": "Somewhat positive",
        "perception_claude": "Somewhat positive",
        "perception_copilot": "Somewhat negative",
        "perception_meta_ai": "Very positive",
        "perception_perplexity": "Somewhat positive",
        "preferred_ai_tool": "Gemini",
        "gemini_experience_rating": "5",
        "nano_banana_concept_rating": "4",
        "nano_banana_future_usage_rating": "10",
        "submission_authorized": "YES",
    })
    for column in (
        "gemini_chat_link",
        "google_doc_link",
        "nano_banana_generation_link",
        "lyria_track_link",
    ):
        row[column] = f"https://example.com/{column}"
    return row


class ParticipantValidationTests(unittest.TestCase):
    def test_valid_participant_and_phone_country_code(self):
        row = valid_row()
        report = validate_participant(row)
        self.assertTrue(report.valid, report.errors + report.missing_proof)
        self.assertEqual(normalize_phone("+91 98765 43210"), "+919876543210")
        self.assertEqual(row["phone_number"], "+919876543210")

    def test_rejects_bad_email_phone_and_rating(self):
        row = valid_row("not-an-email")
        row["phone_number"] = "1234"
        row["gemini_experience_rating"] = "6"
        report = validate_participant(row)
        self.assertFalse(report.valid)
        self.assertTrue(any("email" in error for error in report.errors))
        self.assertTrue(any("Phone number" in error for error in report.errors))
        self.assertTrue(any("gemini_experience_rating" in error for error in report.errors))

    def test_preferred_tool_requires_a_tool_name_not_a_perception(self):
        row = valid_row()
        row["preferred_ai_tool"] = "Very positive"
        report = validate_participant(row)
        self.assertTrue(any("preferred_ai_tool" in error for error in report.errors))

    def test_tools_used_accepts_multiple_live_options_and_rejects_unknown_values(self):
        row = valid_row()
        report = validate_participant(row)
        self.assertTrue(report.valid, report.errors + report.missing_proof)

        row["tools_used"] = "Gemini Chat|Nano Banana"
        report = validate_participant(row)
        self.assertTrue(any("tools_used" in error for error in report.errors))

    def test_iteration_ranges_require_the_live_en_dash_format(self):
        row = valid_row()
        row["nano_banana_iterations"] = "1-2"
        report = validate_participant(row)
        self.assertTrue(any("nano_banana_iterations" in error for error in report.errors))

    def test_follow_up_count_is_checked_only_when_provided(self):
        row = valid_row()
        row["nano_banana_followup_prompts"] = "Only one"
        report = validate_participant(row)
        self.assertTrue(any("2 to 5" in error for error in report.errors))

    def test_blank_optional_followups_and_usage_description_are_allowed(self):
        row = valid_row()
        row["nano_banana_followup_prompts"] = "NA"
        row["tools_usage_description"] = None
        report = validate_participant(row)
        self.assertTrue(report.valid, report.errors + report.missing_proof)
        row["nano_banana_followup_prompts"] = float("nan")
        report = validate_participant(row)
        self.assertTrue(report.valid, report.errors + report.missing_proof)

    def test_original_prompt_text_is_preserved(self):
        row = valid_row()
        original = "First line,\nsecond line!  "
        row["nano_banana_prompt"] = original
        report = validate_participant(row)
        self.assertTrue(report.valid, report.errors + report.missing_proof)
        self.assertEqual(row["nano_banana_prompt"], original)

    def test_duplicate_email_and_cross_participant_proof_are_detected(self):
        first = valid_row()
        second = valid_row()
        second["full_name"] = "Morgan Example"
        second["google_doc_link"] = first["google_doc_link"]
        emails, links = duplicate_records([first, second])
        self.assertIn("alex@example.com", emails)
        self.assertIn("https://example.com/google_doc_link", links)
        self.assertEqual(links["https://example.com/google_doc_link"], [1, 2])

    def test_pre_survey_email_matching_reads_success_status(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "pre_results.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Gmail ID", "Status"])
            sheet.append(["Alex@Example.com", "SUCCESS"])
            workbook.save(path)
            self.assertEqual(
                load_pre_survey_matches(path),
                {"alex@example.com": "SUCCESS"},
            )


if __name__ == "__main__":
    unittest.main()
