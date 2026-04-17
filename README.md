# Jira % Effort Monthly Automation Starter

This package is a starter kit for your monthly Jira-to-Finance effort process.

## What it does

- Pulls previous month's completed Jira issues from the `DATA` project
- Validates labels
  - flags missing labels
  - flags multiple labels
  - flags ambiguous labels
  - flags unmapped labels
- Stops before updating Heather's workbook if any review flags exist
- Calculates `% Effort` by mapped Finance department
- Updates the target month column in the shared Excel workbook
- Sends an email notification after success
- Sends a review-needed email with attachment if the run is blocked

## Files

- `main.py` - main automation script
- `config.example.json` - template config
- `label_map.json` - Jira label to Finance department mapping
- `requirements.txt` - Python dependencies

## Setup

1. Create a project folder and copy these files into it.
2. Create a virtual environment.
3. Install dependencies.
4. Copy `config.example.json` to `config.json`.
5. Fill in Jira, workbook, and email settings in `config.json`.
6. Test against a copy of Heather's workbook first.

### Windows PowerShell example

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
copy config.example.json config.json
python main.py
```

## Important assumptions to validate

You will likely need to customize the Excel-writing portion after inspecting the real workbook.

The current script assumes:

- The workbook already exists
- The target worksheet already exists
- Row 1 contains month headers like `Mar 2026`
- Column A contains department names exactly matching values like `D100 - Digital Content`
- The script should write percentages into the matching month column

If Heather's workbook instead uses:
- separate dept ID and name columns
- formulas or named ranges
- a chart source table with different structure
- merged cells or month groups

then `update_excel_workbook()` should be adjusted.

## Security notes

Do not commit live credentials to git.

Better options:
- environment variables
- Windows Credential Manager
- `.env` files excluded by `.gitignore`
- a secrets manager

## Suggested Codex prompt

Use this when you move the project into Codex:

> Review this Jira monthly effort automation starter. Improve it for production use. Add tests, safer credential handling, logging polish, and adapt the Excel update logic to the actual workbook structure. Keep the core rule that Excel must only be updated when there are no missing, ambiguous, multiple, or unmapped labels.

## Recommended next upgrades

- add unit tests for label classification
- move secrets to environment variables
- attach raw flagged issue list as CSV and XLSX
- add backup copy of workbook before writing
- support dry-run mode
- support command-line override for month
- use Microsoft Graph or Outlook instead of raw SMTP if preferred
- create a scheduler wrapper for Windows Task Scheduler
