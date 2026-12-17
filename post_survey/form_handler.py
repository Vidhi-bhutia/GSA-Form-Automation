"""Accessible Playwright locators for the Gemini Product Trial Post-Survey."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any

from playwright.sync_api import (
    Browser,
    BrowserContext,
    Locator,
    Page,
    TimeoutError as PlaywrightTimeoutError,
)

from config import (
    FORM_TITLE,
    MATRIX_LABEL,
    OPTIONAL_EMPTY_MARKERS,
    OPTIONAL_COLUMNS,
    QUESTION_LABELS,
    RATING_RANGES,
    TOOLS,
)

CONFIRMATION_TEXT = (
    "thanks for completing this form",
    "your response has been recorded",
    "your response has been submitted",
    "response successfully submitted",
    "thank you for your response",
)
CHALLENGE_TEXT = (
    "captcha",
    "verify you are human",
    "one-time password",
    "enter the otp",
    "verify your identity",
    "sign in to continue",
)
MAX_FORM_PAGES = 35


class FormError(RuntimeError):
    """Raised when an expected form field or response is unavailable."""


class ManualReviewRequired(FormError):
    """Raised when CAPTCHA, OTP, login or human verification is required."""


class SubmissionUncertain(FormError):
    """Raised after Submit when the confirmation state cannot be verified."""


@dataclass(frozen=True)
class FormOutcome:
    status: str
    confirmation: str = ""
    failed_section: str = ""
    error: str = ""


FIELD_SECTIONS = {
    "full_name": "Participant Details",
    "email": "Participant Details",
    "phone_number": "Participant Details",
    "college_name": "Participant Details",
    "year_of_study": "Participant Details",
    "branch": "Participant Details",
    "state": "Participant Details",
    "city": "Participant Details",
    "ambassador_name": "Ambassador Details",
    "ambassador_email": "Ambassador Details",
    "ambassador_gid": "Ambassador Details",
    "plan_area": "2027 Plan",
    "motto_2027": "2027 Plan",
    "plan_description": "2027 Plan",
    "gemini_chat_link": "2027 Plan",
    "google_doc_link": "2027 Plan",
    "nano_banana_prompt": "2027 Plan",
    "nano_banana_generation_link": "2027 Plan",
    "nano_banana_followup_prompts": "2027 Plan",
    "lyria_prompt": "2027 Plan",
    "lyria_track_link": "2027 Plan",
    "the_win": "Build Reflections",
    "the_friction": "Build Reflections",
    "the_idea": "Build Reflections",
    "tools_used": "Build Reflections",
    "tools_usage_description": "Build Reflections",
    "used_nano_banana_before": "Nano Banana and Lyria Deep Dive",
    "used_lyria_before": "Nano Banana and Lyria Deep Dive",
    "nano_banana_first_output_usability": "Nano Banana and Lyria Deep Dive",
    "lyria_first_output_usability": "Nano Banana and Lyria Deep Dive",
    "nano_banana_iterations": "Nano Banana and Lyria Deep Dive",
    "lyria_iterations": "Nano Banana and Lyria Deep Dive",
    "preferred_ai_tool": "AI Tool Perception",
    "gemini_experience_rating": "Ratings",
    "nano_banana_concept_rating": "Ratings",
    "nano_banana_future_usage_rating": "Ratings",
}

TEXT_FIELDS = {
    "full_name", "email", "phone_number", "college_name", "branch", "state",
    "city", "ambassador_name", "ambassador_email", "ambassador_gid", "plan_area",
    "motto_2027", "plan_description", "gemini_chat_link",
    "google_doc_link", "nano_banana_prompt", "nano_banana_generation_link",
    "nano_banana_followup_prompts", "lyria_prompt", "lyria_track_link",
    "the_win", "the_friction", "the_idea", "tools_usage_description",
    "nano_banana_first_output_usability", "lyria_first_output_usability",
    "nano_banana_iterations", "lyria_iterations",
}
CHOICE_FIELDS = {
    "year_of_study", "used_nano_banana_before", "used_lyria_before",
    "preferred_ai_tool",
}
MATRIX_COLUMNS = set(TOOLS)
RATING_FIELDS = set(RATING_RANGES)


def _label_pattern(label: str) -> re.Pattern[str]:
    normalized = re.sub(r"\s+", " ", label.strip()).rstrip("?.:")
    expression = re.escape(normalized).replace(r"\ ", r"\s+").replace("/", r"\x2f")
    return re.compile(expression + r"[\s?.:]*", re.IGNORECASE)


def _visible(locator: Locator) -> list[Locator]:
    return [locator.nth(index) for index in range(locator.count()) if locator.nth(index).is_visible()]


def _answer_controls(locator: Locator) -> list[Locator]:
    matches = _visible(locator)
    primary = [match for match in matches if match.get_attribute("placeholder") != "Find an option"]
    return primary or matches


def _question_scope(page: Page, label: str) -> Locator | None:
    pattern = _label_pattern(label)
    for role in ("group", "radiogroup"):
        matches = _visible(page.get_by_role(role, name=pattern))
        if len(matches) == 1:
            return matches[0]
        if len(matches) > 1:
            raise FormError(f"Multiple visible {role}s match the question '{label}'.")
    return None


def _named_field(page: Page, role: str, label: str) -> Locator | None:
    matches = _answer_controls(page.get_by_role(role, name=_label_pattern(label)))
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        raise FormError(f"Multiple visible {role} controls match '{label}'.")
    return None


def _field_control(page: Page, label: str, scope: Locator | None) -> Locator | None:
    if scope is not None:
        for role in ("textbox", "combobox"):
            matches = _answer_controls(scope.get_by_role(role))
            if len(matches) == 1:
                return matches[0]
            if len(matches) > 1:
                raise FormError(f"Multiple controls found for '{label}'.")
        controls = _visible(scope.locator("input:not([type='hidden']), textarea, select"))
        if len(controls) == 1:
            return controls[0]
    return _named_field(page, "textbox", label) or _named_field(page, "combobox", label)


def _select_dropdown_option(page: Page, control: Locator, label: str, answer: str) -> None:
    if control.get_attribute("aria-expanded") != "true":
        control.click(timeout=8000)

    search_inputs = _visible(page.get_by_placeholder("Find an option"))
    if len(search_inputs) > 1:
        raise FormError(f"Multiple option search fields are open for '{label}'.")
    search_control = search_inputs[0] if search_inputs else control
    tag_name = search_control.evaluate("(element) => element.tagName.toLowerCase()")
    if tag_name in {"input", "textarea"}:
        search_control.fill(answer, timeout=8000)

    option = page.get_by_role("option", name=answer, exact=True)
    try:
        option.wait_for(state="visible", timeout=8000)
    except PlaywrightTimeoutError as exc:
        raise FormError(f"The option '{answer}' did not appear for '{label}'.") from exc
    if option.count() != 1:
        raise FormError(f"The option '{answer}' is not unique for '{label}'.")
    if (
        option.get_attribute("aria-selected") != "true"
        and option.get_attribute("aria-checked") != "true"
    ):
        option.click(timeout=8000)


def _select_or_type(page: Page, label: str, answer: str) -> None:
    scope = _question_scope(page, label)
    control = _field_control(page, label, scope)
    if control is None:
        raise FormError(f"Could not identify the answer control for '{label}'.")
    tag_name = control.evaluate("(element) => element.tagName.toLowerCase()")
    if tag_name == "select":
        control.select_option(label=answer, timeout=8000)
        return
    role = control.get_attribute("role")
    if role == "combobox" or control.get_attribute("aria-autocomplete"):
        _select_dropdown_option(page, control, label, answer)
        if control.get_attribute("aria-expanded") == "true":
            page.keyboard.press("Escape")
        return
    control.fill(answer, timeout=8000)


def _select_choice(page: Page, label: str, answer: str) -> None:
    scope = _question_scope(page, label)
    if scope is None:
        _select_or_type(page, label, answer)
        return

    radio = scope.get_by_role("radio", name=answer, exact=True)
    if radio.count() == 1:
        radio.check(timeout=8000)
        return
    checkbox = scope.get_by_role("checkbox", name=answer, exact=True)
    if checkbox.count() == 1:
        checkbox.check(timeout=8000)
        return

    combos = _visible(scope.get_by_role("combobox"))
    if len(combos) == 1:
        _select_or_type(page, label, answer)
        return

    option = scope.get_by_role("option", name=answer, exact=True)
    if option.count() == 1:
        option.click(timeout=8000)
        return
    raise FormError(f"Recorded option is not uniquely available for '{label}'.")


def _select_tools(page: Page, label: str, value: str) -> None:
    scope = _question_scope(page, label)
    selections = [item.strip() for item in value.split("|") if item.strip()]
    if not selections:
        raise FormError(f"No recorded tool selections were supplied for '{label}'.")
    if scope is None:
        combo = _named_field(page, "combobox", label)
        if combo is None:
            raise FormError(f"Could not identify the multi-select control for '{label}'.")
        for selection in selections:
            _select_dropdown_option(page, combo, label, selection)
        if combo.get_attribute("aria-expanded") == "true":
            page.keyboard.press("Escape")
        return

    container = scope
    combos = _answer_controls(container.get_by_role("combobox"))
    combo = combos[0] if combos else None
    for selection in selections:
        checkbox = container.get_by_role("checkbox", name=selection, exact=True)
        if checkbox.count() == 1:
            checkbox.check(timeout=8000)
            continue
        if combo is not None:
            _select_dropdown_option(page, combo, label, selection)
            continue
        option = container.get_by_role("option", name=selection, exact=True)
        if option.count() == 1:
            if (
                option.get_attribute("aria-selected") != "true"
                and option.get_attribute("aria-checked") != "true"
            ):
                option.click(timeout=8000)
            continue
        raise FormError(f"Tool '{selection}' is not an available choice for '{label}'.")
    if combo is not None and combo.get_attribute("aria-expanded") == "true":
        page.keyboard.press("Escape")


def _form_values(
    answers: dict[str, Any],
    common: dict[str, str],
) -> dict[str, Any]:
    values = {
        key: value
        for key, value in answers.items()
        if (key in QUESTION_LABELS or key in MATRIX_COLUMNS)
        and key != "submission_authorized"
    }
    values.update({
        "ambassador_name": common["ambassador_name"],
        "ambassador_email": common["ambassador_email"],
        "ambassador_gid": common["ambassador_gid"],
    })
    return values


def _select_matrix(page: Page, answers: dict[str, Any]) -> bool:
    headings = page.get_by_role("heading", name=_label_pattern(MATRIX_LABEL))
    if headings.count() == 0:
        return False
    for column, tool in TOOLS.items():
        answer = str(answers.get(column, "")).strip()
        if not answer:
            raise FormError(f"Missing recorded perception for {tool}.")
        row = page.get_by_role("group", name=tool, exact=True)
        if row.count() != 1:
            raise FormError(f"Could not uniquely identify the matrix row for '{tool}'.")
        radio = row.get_by_role("radio", name=f"{tool}, {answer}", exact=True)
        if radio.count() != 1:
            raise FormError(f"Perception option is unavailable for '{tool}'.")
        radio.check(timeout=8000)
    return True


def _rating_locator(scope: Locator, rating: int) -> Locator:
    names = (str(rating), f"{rating} star", f"{rating} stars", f"Rating {rating}")
    for role in ("radio", "button"):
        for name in names:
            match = scope.get_by_role(role, name=name, exact=True)
            if match.count() == 1:
                return match.first
    raise FormError(f"Could not identify an accessible star for rating {rating}.")


def _select_rating(page: Page, key: str, answer: Any) -> None:
    label = QUESTION_LABELS[key]
    try:
        rating = int(float(str(answer).strip()))
    except ValueError as exc:
        raise FormError(f"Invalid rating supplied for '{label}'.") from exc
    minimum, maximum = RATING_RANGES[key]
    if not minimum <= rating <= maximum:
        raise FormError(f"Rating for '{label}' must be between {minimum} and {maximum}.")
    scope = _question_scope(page, label)
    if scope is None:
        raise FormError(f"Could not identify the rating question '{label}'.")
    control = _rating_locator(scope, rating)
    tag_name = control.evaluate("(element) => element.tagName.toLowerCase()")
    if tag_name == "input" and control.get_attribute("type") == "radio":
        control.check(timeout=8000)
    else:
        control.click(timeout=8000)
    checked = control.get_attribute("aria-checked") == "true"
    pressed = control.get_attribute("aria-pressed") == "true"
    if tag_name == "input":
        checked = control.is_checked()
    if not (checked or pressed):
        state = control.evaluate(
            "(element) => element.getAttribute('data-state') || "
            "element.getAttribute('aria-checked') || element.getAttribute('aria-pressed') || ''"
        )
        if state not in {"checked", "on", "true"}:
            raise FormError(f"Could not verify the selected star for '{label}'.")


def _fill_text(page: Page, key: str, value: str) -> None:
    label = QUESTION_LABELS[key]
    scope = _question_scope(page, label)
    control = _field_control(page, label, scope)
    if control is None:
        raise FormError(f"Could not identify the text field '{label}'.")
    if key == "phone_number":
        to_fill = value
        question_text = scope.inner_text().casefold() if scope else ""
        if "+91" in question_text or "india" in question_text:
            to_fill = re.sub(r"\D", "", value)[-10:]
        control.fill(to_fill, timeout=8000)
        return
    if (
        control.evaluate("(element) => element.tagName.toLowerCase()") == "select"
        or control.get_attribute("role") == "combobox"
        or control.get_attribute("aria-autocomplete")
    ):
        _select_or_type(page, label, value)
        return
    to_fill = value
    if key == "phone_number":
        local_number = re.sub(r"\D", "", value)
        question_text = scope.inner_text().casefold() if scope else ""
        if "+91" in question_text or "india" in question_text:
            to_fill = local_number[-10:]
    control.fill(to_fill, timeout=8000)


def _fill_field(page: Page, key: str, value: Any) -> bool:
    if key in OPTIONAL_COLUMNS and (
        value is None or str(value).strip().casefold() in OPTIONAL_EMPTY_MARKERS
    ):
        return True
    label = QUESTION_LABELS[key]
    scope = _question_scope(page, label)
    if scope is None:
        named = any(
            _named_field(page, role, label) is not None
            for role in ("textbox", "combobox")
        )
        if not named:
            return False
    text_value = str(value)
    if key in {
        "full_name", "email", "phone_number", "college_name", "branch",
        "state", "city", "ambassador_name", "ambassador_email", "ambassador_gid",
        "year_of_study", "used_nano_banana_before",
        "used_lyria_before", "preferred_ai_tool", "gemini_chat_link",
        "google_doc_link", "nano_banana_generation_link", "lyria_track_link",
    }:
        text_value = text_value.strip()
    if key in TEXT_FIELDS:
        try:
            _fill_text(page, key, text_value)
        except FormError:
            _select_choice(page, label, text_value.strip())
    elif key == "tools_used":
        _select_tools(page, label, text_value)
    elif key in CHOICE_FIELDS:
        _select_choice(page, label, text_value.strip())
    elif key in RATING_FIELDS:
        _select_rating(page, key, value)
    else:
        raise FormError(f"No form handler is defined for '{key}'.")
    return True


def _is_challenge(page: Page) -> bool:
    body = page.locator("body").inner_text(timeout=5000).casefold()
    return any(phrase in body for phrase in CHALLENGE_TEXT)


def _check_title(page: Page) -> None:
    body = page.locator("body").inner_text(timeout=8000)
    if FORM_TITLE.casefold() not in body.casefold():
        raise FormError(f"Unexpected form. Expected title '{FORM_TITLE}'.")


def _inspect(page: Page) -> list[str]:
    controls = page.locator(
        "input:not([type='hidden']), textarea, select, "
        "[role='textbox'], [role='combobox'], [role='radio'], [role='checkbox']"
    )
    descriptions = []
    for index in range(controls.count()):
        control = controls.nth(index)
        if not control.is_visible():
            continue
        description = control.evaluate(
            """element => ({
                role: element.getAttribute('role') || element.type || element.tagName.toLowerCase(),
                label: element.getAttribute('aria-label') || element.getAttribute('placeholder') ||
                    element.labels?.[0]?.innerText || '',
                name: element.getAttribute('name') || '',
                value: element.value || ''
            })"""
        )
        descriptions.append(
            f"{description['role']} | label={description['label']!r} | name={description['name']!r}"
        )
    return descriptions


def inspect_form(page: Page, url: str, timeout_ms: int) -> list[str]:
    page.set_default_timeout(timeout_ms)
    page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
    page.locator("body").wait_for(state="visible", timeout=timeout_ms)
    try:
        page.wait_for_load_state("networkidle", timeout=min(timeout_ms, 5000))
    except PlaywrightTimeoutError:
        pass
    _check_title(page)
    return _inspect(page)


def fill_form(
    page: Page,
    answers: dict[str, Any],
    common: dict[str, str],
    url: str,
    timeout_ms: int,
    submit: bool,
    interactive_manual_review: bool = False,
) -> FormOutcome:
    page.set_default_timeout(timeout_ms)
    page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
    page.locator("body").wait_for(state="visible", timeout=timeout_ms)
    try:
        page.wait_for_load_state("networkidle", timeout=min(timeout_ms, 5000))
    except PlaywrightTimeoutError:
        pass
    _check_title(page)

    values = _form_values(answers, common)
    required_keys = (
        set(TEXT_FIELDS)
        | CHOICE_FIELDS
        | RATING_FIELDS
        | {"tools_used", "ambassador_name", "ambassador_email", "ambassador_gid"}
    ) - set(OPTIONAL_COLUMNS)
    filled: set[str] = set()
    matrix_filled = False

    for _ in range(MAX_FORM_PAGES):
        if _is_challenge(page):
            if not interactive_manual_review:
                raise ManualReviewRequired(
                    "CAPTCHA, OTP, sign-in or participant verification needs manual action."
                )
            input(
                "Complete the CAPTCHA/login/OTP manually in the browser, then press Enter to continue..."
            )
            if _is_challenge(page):
                raise ManualReviewRequired("Manual verification is still required.")
        for key in values:
            if key in MATRIX_COLUMNS:
                continue
            try:
                if _fill_field(page, key, values[key]):
                    filled.add(key)
            except FormError:
                raise
            except Exception as exc:
                raise FormError(f"Could not fill '{QUESTION_LABELS.get(key, key)}': {exc}") from exc
        matrix_filled = _select_matrix(page, values) or matrix_filled

        next_button = _visible_button(page, ("Next", "Continue"))
        submit_button = _visible_button(page, ("Submit", "Send"))
        if next_button is not None:
            next_button.click(timeout=8000)
            page.wait_for_load_state("domcontentloaded", timeout=min(timeout_ms, 5000))
            continue
        if submit_button is None:
            raise FormError("No Next or Submit control found; the form may have changed.")
        missing = sorted(required_keys - filled)
        if missing or not matrix_filled:
            raise FormError("Unable to verify required fields: " + ", ".join(missing or ["perception matrix"]))
        if not submit:
            return FormOutcome("PREVIEWED", "All mapped questions were filled and checked.")

        try:
            submit_button.click(timeout=8000)
            confirmation = page.get_by_text(
                re.compile("|".join(re.escape(text) for text in CONFIRMATION_TEXT), re.I)
            ).first
            confirmation.wait_for(state="visible", timeout=timeout_ms)
            return FormOutcome("SUCCESS", confirmation.inner_text().strip())
        except Exception as exc:
            raise SubmissionUncertain(
                "Submit was activated but the success confirmation could not be verified."
            ) from exc
    raise FormError(f"The form exceeded the {MAX_FORM_PAGES}-page limit.")


def _visible_button(page: Page, names: tuple[str, ...]) -> Locator | None:
    for name in names:
        matches = _visible(page.get_by_role("button", name=re.compile(rf"^{re.escape(name)}$", re.I)))
        if matches:
            return matches[0]
    return None


def open_participant_context(browser: Browser) -> BrowserContext:
    return browser.new_context()

