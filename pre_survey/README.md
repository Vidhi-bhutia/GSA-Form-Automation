# Gemini Product Trial Pre-Survey Automation

Standalone Python/Playwright script for previewing and, when explicitly authorized, submitting participant-provided responses. It has no web app, dashboard, or GUI.

## Live form inspection

The configured form was inspected in a read-only browser preview. Its title and named controls match the requested survey. It is a single-page form with a perception matrix containing these exact row labels:

- `AI Mode`
- `Gemini`
- `Claude`
- `Copilot`
- `Meta AI`
- `ChatGPT`
- `Perplexity`

The confidence question asks for a 1-5 rating, while the live form currently offers 0-10. The script reports this discrepancy and only selects a recorded 1-5 value that is present in the form. Confirm with the form owner whether this mismatch is intentional before submitting.

The live form has not been submitted or tested with participant data. Use the default preview mode first and inspect the browser behavior before enabling `--submit`.

The automation deliberately stops rather than guessing when a question, rating, matrix row, answer, form title, or submission confirmation cannot be identified safely.

## Windows installation

Open the VS Code terminal and run:

```powershell
cd pre_survey
py -3.10 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
playwright install chromium
```

If PowerShell prevents venv activation, run `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` in that terminal, then activate again. Python 3.10 or newer is required.

## Configuration

Edit `.env` (not `.env.example`) and replace each placeholder:

```dotenv
FORM_URL=https://your-real-form-url
AMBASSADOR_GID=your-ambassador-gid
AMBASSADOR_EMAIL=your-ambassador-email@example.com
HEADLESS=False
TIMEOUT=30000
```

`HEADLESS=False` shows Chromium, which is useful for preview and manual verification. The GID and email are shared across participants. Do not commit `.env`; it is ignored by Git.

## Input workbook

`students.xlsx` is a header-only template. Add one row per participant, using their actual answers:

| Column | Contents |
| --- | --- |
| `Full Name` | Participant's name |
| `Gmail ID` | Registered Gmail address; preserve the same address for the Post-Survey |
| `Most Used AI Tool` | Exact option text on the form |
| `Usage Frequency` | Exact option text on the form |
| `Confidence Rating` | Integer 1-5 |
| `Perception: <tool label>` | One column per matrix row, using the exact labels listed above |
| `Submission Authorized` | `Yes` only when delegated submission is authorized; otherwise `No` |

Never leave required answers blank or fill in opinions on behalf of participants. The sample workbook contains all seven exact perception columns, with no fabricated participant rows.

## Run

From `pre_survey` with the virtual environment active:

```powershell
python pre_survey.py
```

Default mode fills the form and advances through its pages for **authorized, complete** rows, but never clicks the final Submit button. It still opens the form and enters the provided data in the browser, so only use participant data you are permitted to handle.

After inspecting the preview and confirming the live form and delegated authorization, explicitly submit:

```powershell
python pre_survey.py --submit
```

Other supported commands:

```powershell
python pre_survey.py --limit 5
python pre_survey.py --submit --limit 5
python pre_survey.py --resume
python pre_survey.py --help
```

`--resume` restores the previous run's preview/submit mode from `.run_state.json`, skips completed records, and retries failed records. `--limit` caps the number of eligible participants processed in that run. Successful and confirmation-uncertain Gmail IDs are not submitted again. If a CAPTCHA, login verification, or participant-specific authentication is encountered, the script pauses for manual action when the browser is visible; headless runs are marked for manual review.

## Output and safety behavior

- `results.xlsx` is updated after each record with status, local timestamp, failure reason, retry count, and confirmation text.
- `automation.log` records progress without participant names or email addresses.
- The script de-duplicates Gmail IDs, validates email/rating/required answers, and requires `Submission Authorized` to be `Yes`.
- Loading/filling failures are retried up to three attempts. Once Submit is activated, an unverified outcome is `CONFIRMATION UNKNOWN` and is never blindly retried.
- The input workbook, result workbook, `.env`, log, and run-state file are excluded by `.gitignore`.

## Manual configuration still required

- Confirm the confidence-scale discrepancy with the form owner.
- Populate `students.xlsx` with actual participant responses and their authorization values.
- Run preview mode and check any form changes before enabling `--submit`.
