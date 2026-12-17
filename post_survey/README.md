# Gemini Product Trial Participant Feedback Automation

Independent Python terminal automation for the December Post-Survey. It has no GUI or web application and does not share code or tracking state with `pre_survey`.

## Live form status and configuration

The live Post-Survey at `https://producttrialfeedback.geministudentambassador.com/` was inspected without submitting. Its title, named fields, required markers, matrix, preferred-tool choices and star-rating controls match the mapping. The inspection also confirmed the real prior-use, usability and iteration options documented below. `Branch / Major` is single-select; `Tools You Used Tonight` is multi-select. **Run `--inspect` and preview before submission.**

Edit `post_survey/.env` and set the ambassador name, Gmail address, and numeric GID. The live `POST_SURVEY_URL` and these ambassador details are supplied as editable settings. `--inspect` only needs the URL and can run before ambassador details are configured. No configuration secrets are logged. If the form has different wording or control roles, update `QUESTION_LABELS` in `config.py` only after inspecting the live form.

## Windows and VS Code setup

From the VS Code PowerShell terminal:

```powershell
cd post_survey
python -m venv venv
venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
python -m playwright install chromium
python generate_template.py
```

If PowerShell blocks activation, run `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` in the same terminal, then activate the venv. Python 3.10+ is required.

`generate_template.py` will not overwrite participant data in an existing `students_post.xlsx`; it refreshes only the known dropdown validations when the expected headers are present. The workbook has colour-coded section headers, frozen panes, filters, wrapped cells, dropdown/rating validations, an Instructions worksheet and a clearly fictional Example worksheet. The automation reads **only** the Students worksheet. `--validate` reports an empty Students sheet rather than treating it as participant-ready.

The form's actual answer formats include prior-use choices (`Never heard of it`, `Had heard of it but never tried`, `Tried it once or twice`, `Use it regularly`), usability phrases, and iteration ranges (`1–2`, `3–5`, `6–10`, `10+`). Use the en dash in the ranges and the exact question wording mapped in `config.py`. A blank, `NA`, or `N/A` follow-up-prompts cell means no prompts; if supplied, provide 2–5 prompts. `preferred_ai_tool` must be a tool name, not a perception value.

## Workbook data and participant checklist

Enter one participant's own responses per Students row. Keep email exactly the same as the Pre-Survey email. Phone numbers accept a 10-digit Indian mobile number or a single `+91` prefix. For `Tools You Used Tonight`, separate one or more exact form options with `|`: `Gemini Chat`, `Gemini Advanced`, `Custom Gems`, `Gemini Canvas`, `Veo`, `Lyria`, `Gemini Deep Research`, `Other`, or `None`. Leave follow-up prompts blank when none were provided; when supplied, provide 2–5 original prompts. Do not copy the Example sheet as real responses.

Before processing, participants should confirm:

- Their Google Doc contains the board title, style, colour palette, motto, track title, genre, hook and lyrics.
- The document uses Google Sans at size 12 and is shared as “Anyone with the link can view.”
- The Lyria track is 15–30 seconds long.
- Generation/proof links belong to their own sessions.

These are participant checks: the program **does not claim to verify** document content, formatting, sharing permissions, track duration or link ownership.

## Commands

Run these commands from `post_survey` with the venv active:

```powershell
python generate_template.py
python post_survey.py --validate
python post_survey.py --inspect
python post_survey.py
python post_survey.py --limit 1
python post_survey.py --submit
python post_survey.py --submit --start-row 10
python post_survey.py --submit --resume
python post_survey.py --submit --retry-failed
python -m unittest discover -s tests -v
```

Default execution previews by filling a fresh browser context but **never clicks Submit**. `--inspect` opens the configured form and lists accessible controls. `--submit` requires `submission_authorized=YES`; no live submission is performed during development/tests.

`--resume` and `--retry-failed` require explicit `--submit`. Failed filling/loading attempts may be retried up to `MAX_RETRIES`. A `CONFIRMATION UNKNOWN` or `MANUAL REVIEW` record is never automatically retried. `--retry-failed` retries only records whose prior status is `FAILED`, not records with uncertain outcomes.

## Pre-Survey email matching

Optionally set `PRE_SURVEY_RESULTS_PATH` in `.env` to the Pre-Survey results workbook. The matcher supports `Gmail ID` or `Email` columns and a `Status` or `Submission Status` column. Only a matching `SUCCESS` status passes; unmatched/incomplete records are skipped and written to `email_mismatch_report.xlsx`. An empty setting allows independent operation and labels the match `UNVERIFIED`.

## Outputs and privacy

- `students_post.xlsx`: private input template.
- `results_post.xlsx`: refreshed after every record with validation, status, retry, confirmation and duration.
- `submissions.db`: independent SQLite idempotency/recovery history.
- `email_mismatch_report.xlsx`: written only when Pre-Survey matching is configured.
- `logs/post_survey.log`: operational logging without participant names/emails.

All participant workbooks, local `.env`, log, and database files are Git-ignored. Do not commit or share participant data.

## Remaining manual setup

1. Configure the actual Post-Survey URL and ambassador email in `.env`.
2. Provide real participant responses and explicit authorization in the Students sheet.
3. Optionally point `PRE_SURVEY_RESULTS_PATH` to the Pre-Survey results workbook.
4. Inspect the live form with `--inspect` and compare every question/option with the supplied mappings.
5. Run preview and resolve any changed question labels, control types, or option text before explicit submission.
