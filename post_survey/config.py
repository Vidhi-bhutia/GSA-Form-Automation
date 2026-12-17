"""Configuration and survey field definitions for the independent Post-Survey."""

from __future__ import annotations

import os
import re
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlparse

from dotenv import load_dotenv


BASE_DIR = Path(__file__).resolve().parent
INPUT_PATH = BASE_DIR / "students_post.xlsx"
RESULTS_PATH = BASE_DIR / "results_post.xlsx"
DATABASE_PATH = BASE_DIR / "submissions.db"
LOG_DIR = BASE_DIR / "logs"
MISMATCH_REPORT_PATH = BASE_DIR / "email_mismatch_report.xlsx"
FORM_TITLE = "PRODUCT TRIAL: PARTICIPANT FEEDBACK! (December)"
MATRIX_LABEL = "What's your perception of the following tools?"

SECTIONS: dict[str, tuple[str, ...]] = {
    "PARTICIPANT DETAILS": (
        "full_name", "email", "phone_number", "college_name", "year_of_study",
        "branch", "state", "city",
    ),
    "2027 PLAN": (
        "plan_area", "motto_2027", "plan_description", "gemini_chat_link",
        "google_doc_link", "nano_banana_prompt", "nano_banana_generation_link",
        "nano_banana_followup_prompts", "lyria_prompt", "lyria_track_link",
    ),
    "BUILD REFLECTIONS": (
        "the_win", "the_friction", "the_idea", "tools_used",
        "tools_usage_description",
    ),
    "NANO BANANA AND LYRIA FEEDBACK": (
        "used_nano_banana_before", "used_lyria_before",
        "nano_banana_first_output_usability", "lyria_first_output_usability",
        "nano_banana_iterations", "lyria_iterations",
    ),
    "AI TOOL PERCEPTION": (
        "perception_gemini", "perception_chatgpt", "perception_claude",
        "perception_copilot", "perception_meta_ai", "perception_perplexity",
        "preferred_ai_tool",
    ),
    "RATINGS": (
        "gemini_experience_rating", "nano_banana_concept_rating",
        "nano_banana_future_usage_rating",
    ),
    "AUTHORIZATION": ("submission_authorized",),
}
COLUMNS = tuple(column for columns in SECTIONS.values() for column in columns)

TOOLS = {
    "perception_gemini": "Gemini",
    "perception_chatgpt": "ChatGPT",
    "perception_claude": "Claude",
    "perception_copilot": "Copilot",
    "perception_meta_ai": "Meta AI",
    "perception_perplexity": "Perplexity",
}
PERCEPTION_OPTIONS = (
    "Very positive",
    "Somewhat positive",
    "Somewhat negative",
    "Very negative",
)
AI_TOOL_OPTIONS = ("Gemini", "ChatGPT", "Claude", "Copilot", "Meta AI", "Perplexity")
YEAR_OPTIONS = ("1st year", "2nd year", "3rd year", "4th year", "5th year")
PREVIOUS_USE_OPTIONS = (
    "Never heard of it",
    "Had heard of it but never tried",
    "Tried it once or twice",
    "Use it regularly",
)
TOOLS_USED_OPTIONS = (
    "Gemini Chat",
    "Gemini Advanced",
    "Custom Gems",
    "Gemini Canvas",
    "Veo",
    "Lyria",
    "Gemini Deep Research",
    "Other",
    "None",
)
USABILITY_OPTIONS = (
    "Worked well right away",
    "Almost there — minor tweaks needed",
    "Took a few tries to get it right",
    "Had to restart or change approach",
)
ITERATION_OPTIONS = ("1\u20132", "3\u20135", "6\u201310", "10+")
OPTIONAL_COLUMNS = frozenset({
    "nano_banana_followup_prompts",
    "tools_usage_description",
})
OPTIONAL_EMPTY_MARKERS = frozenset({"", "na", "n/a", "none", "not applicable", "<na>"})

QUESTION_LABELS = {
    "full_name": "Full Name",
    "email": "Email Id",
    "phone_number": "Phone Number",
    "college_name": "College / University Name",
    "year_of_study": "Year of Study",
    "branch": "Branch / Major",
    "state": "Select State",
    "city": "City",
    "ambassador_name": "Ambassador Name",
    "ambassador_email": "Ambassador's Gmail Address",
    "ambassador_gid": "Ambassador's GID",
    "plan_area": "Which area of your life is your 2027 plan about?",
    "motto_2027": "Your 2027 Motto",
    "plan_description": "What does your 2027 look like?",
    "gemini_chat_link": "Share the link to your Gemini chat where you planned your 2027.",
    "google_doc_link": "Google Document Link",
    "nano_banana_prompt": "Your Nano Banana Prompt",
    "nano_banana_generation_link": "Nano Banana Generation Link",
    "nano_banana_followup_prompts": "Key Follow-up Prompts (Nano Banana)",
    "lyria_prompt": "Your Lyria Prompt (Motivational Track)",
    "lyria_track_link": "Your Lyria Track Link",
    "the_win": "The Win",
    "the_friction": "The Friction",
    "the_idea": "The Idea",
    "tools_used": "Tools You Used Tonight",
    "tools_usage_description": "How did you use above mentioned tools?",
    "used_nano_banana_before": "Had you used Nano Banana before this session?",
    "used_lyria_before": "Had you used Lyria before this session?",
    "nano_banana_first_output_usability": "How usable was your first Nano Banana output?",
    "lyria_first_output_usability": "How usable was your first track from Lyria?",
    "nano_banana_iterations": "How many iterations it took before the Nano Banana vision board felt complete?",
    "lyria_iterations": "How many iterations it took before the Lyria track felt complete?",
    "preferred_ai_tool": (
        "Based on this event, which of these generative AI tools do you prefer to use most in the future? "
        "Please only select 1 answer."
    ),
    "gemini_experience_rating": "How was your overall experience using Google Gemini?",
    "nano_banana_concept_rating": "How well did Nano Banana bring your dream concept to life?",
    "nano_banana_future_usage_rating": "How likely are you to use Nano Banana again in the future?",
}

TEXT_COLUMNS = (
    "full_name", "email", "phone_number", "college_name", "branch", "state",
    "city", "plan_area", "motto_2027", "plan_description", "gemini_chat_link",
    "google_doc_link", "nano_banana_prompt", "nano_banana_generation_link",
    "nano_banana_followup_prompts", "lyria_prompt", "lyria_track_link",
    "the_win", "the_friction", "the_idea", "tools_usage_description",
    "nano_banana_first_output_usability", "lyria_first_output_usability",
    "nano_banana_iterations", "lyria_iterations",
)
PROOF_LINK_COLUMNS = (
    "gemini_chat_link", "google_doc_link", "nano_banana_generation_link",
    "lyria_track_link",
)
RATING_RANGES = {
    "gemini_experience_rating": (1, 5),
    "nano_banana_concept_rating": (1, 5),
    "nano_banana_future_usage_rating": (1, 10),
}
RESULT_COLUMNS = (
    "Serial Number", "Excel Row Number", "Full Name", "Email",
    "Pre-Survey Match Status", "Validation Status", "Submission Status",
    "Failed Section", "Error Description", "Retry Count",
    "Submission Timestamp", "Confirmation Message", "Execution Duration",
)


@dataclass(frozen=True)
class Settings:
    post_survey_url: str
    ambassador_name: str
    ambassador_email: str
    ambassador_gid: str
    headless: bool
    timeout_ms: int
    max_retries: int
    pre_survey_results_path: Path | None


class ConfigurationError(ValueError):
    """Raised when required environment configuration is invalid."""


def _required(name: str, default: str | None = None) -> str:
    value = os.getenv(name, default)
    if value is None or not value.strip():
        raise ConfigurationError(f"{name} must be set in post_survey/.env.")
    return value.strip()


def _boolean(name: str, default: str) -> bool:
    value = _required(name, default).casefold()
    if value in {"true", "1", "yes"}:
        return True
    if value in {"false", "0", "no"}:
        return False
    raise ConfigurationError(f"{name} must be True or False.")


def load_settings(require_ambassador: bool = True) -> Settings:
    load_dotenv(BASE_DIR / ".env")
    url = _required("POST_SURVEY_URL")
    if "PASTE_" in url.upper():
        raise ConfigurationError("Replace POST_SURVEY_URL in post_survey/.env.")
    parsed_url = urlparse(url)
    if parsed_url.scheme not in {"http", "https"} or not parsed_url.netloc:
        raise ConfigurationError("POST_SURVEY_URL must be a complete http(s) URL.")
    ambassador_name = _required("AMBASSADOR_NAME") if require_ambassador else os.getenv("AMBASSADOR_NAME", "").strip()
    ambassador_email = _required("AMBASSADOR_EMAIL") if require_ambassador else os.getenv("AMBASSADOR_EMAIL", "").strip()
    ambassador_gid = _required("AMBASSADOR_GID") if require_ambassador else os.getenv("AMBASSADOR_GID", "").strip()
    if require_ambassador and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", ambassador_email):
        raise ConfigurationError("AMBASSADOR_EMAIL is not a valid email address.")
    if require_ambassador and not re.fullmatch(r"[0-9]+", ambassador_gid):
        raise ConfigurationError("AMBASSADOR_GID must contain digits only.")
    try:
        timeout = int(_required("TIMEOUT", "30000"))
        retries = int(_required("MAX_RETRIES", "3"))
    except ValueError as exc:
        raise ConfigurationError("TIMEOUT and MAX_RETRIES must be integers.") from exc
    if timeout < 1000 or retries < 1:
        raise ConfigurationError("TIMEOUT must be >=1000 and MAX_RETRIES must be >=1.")
    pre_survey_value = os.getenv("PRE_SURVEY_RESULTS_PATH", "").strip()
    return Settings(
        post_survey_url=url,
        ambassador_name=ambassador_name,
        ambassador_email=ambassador_email,
        ambassador_gid=ambassador_gid,
        headless=_boolean("HEADLESS", "False"),
        timeout_ms=timeout,
        max_retries=retries,
        pre_survey_results_path=Path(pre_survey_value).expanduser() if pre_survey_value else None,
    )
