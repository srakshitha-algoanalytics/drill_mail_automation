# Monthly Mock Drill Email Automation

This automation reads the unit-wise mock drill schedule, finds the drill planned for the run month, attaches the matching SOP, and emails the monthly reminder.

## Files

- `email_automation.py` - main automation script
- `Mock Drill Plan - Unit_II.xlsx` - current Unit 2 schedule
- `sop_attachments/` - place SOP files here
- `logs/email_automation.log` - run logs
- `.env.example` - SMTP/email configuration template

## SOP Format

Use **PDF** if possible. It is the safest format because everyone can open it and formatting will not shift.

The script also supports `.docx` and `.doc`. Put SOP files in `sop_attachments/` and name each file exactly like the drill name in the Excel sheet, for example:

- `Fire.pdf`
- `Elecrtic Shock.pdf`
- `Spillage of oil.pdf`
- `Snake bite.pdf`

## Setup

1. Copy `.env.example` to `.env`.
2. Fill SMTP details in `.env`.
3. Keep the testing recipient as:

```text
EMAIL_RECIPIENTS=sminde@algoanalytics.com
```

## Test Without Sending

Run this to preview the June email without sending:

```powershell
python email_automation.py --date 2026-06-01 --dry-run
```

Run this to force a preview for today's month even if today is not the 1st:

```powershell
python email_automation.py --force --dry-run
```

## Send Email

On the 1st of the month:

```powershell
python email_automation.py
```

For testing on any date:

```powershell
python email_automation.py --date 2026-06-01 --force
```

## Add Unit 1 and Unit 3

Place the other schedule files in this same folder using names like:

- `Mock Drill Plan - Unit_I.xlsx`
- `Mock Drill Plan - Unit_III.xlsx`

The script automatically reads `Mock Drill Plan - Unit*.xlsx`.

## Schedule Monthly on Windows

After `.env` is configured, create a Windows Task Scheduler task:

- Trigger: Monthly, day `1`, preferred time
- Action: Start a program
- Program: `python`
- Arguments: `email_automation.py`
- Start in: this folder

Current folder:

```text
C:\Users\S Rakshita\Documents\Algoanalytics\email_automation
```
