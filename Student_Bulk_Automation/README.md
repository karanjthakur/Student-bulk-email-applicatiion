# Student Bulk Automation

A local Python tool that prepares individual result PDFs from a combined PDF and a student Excel workbook, then optionally emails those PDFs through Gmail.

## Requirements

- Windows
- Python 3.10 or newer
- Internet access for package installation and email delivery
- An authorized Gmail or Google Workspace account
- A Google app password if the account uses 2-Step Verification

## Input Files

Keep these files in the application folder:

- `students.xlsx`
  - First worksheet
  - Exact heading names: `Seat No`, `Name`, `Email`
- `pdfs/`
  - Contains exactly one combined PDF while preparing a batch
- `demo.pdf`
  - Included demo file; it is not used unless copied into `pdfs/`

The source PDF must contain one readable `Seat No` line and one `Name` line per page. Example:

```text
Seat No: A001
Name: Student Name
```

## Installation

Open PowerShell and change to the application folder:

```powershell
cd "C:\Users\admin\Documents\Student_Bulk_Automation"
```

Create and activate a virtual environment:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirement.txt
```

If PowerShell blocks virtual-environment activation, use Command Prompt instead:

```cmd
.venv\Scripts\activate.bat
python -m pip install -r requirement.txt
```

## Prepare a Batch

Close `students.xlsx` and place exactly one combined result PDF in `pdfs/`.

Run:

```powershell
python results.py prepare
```

The command creates:

- `review/matches.xlsx` - student-to-page verification report
- `review/result-*.pdf` - individual PDF attachments
- `review/batch.json` - digest-protected batch manifest
- `review/issues.txt` - validation findings

Review `matches.xlsx` and the individual PDFs before any email is sent. A validation error blocks preparation and is recorded in `review/issues.txt`.

Changes to `students.xlsx` or the source PDF require running `prepare` again.

## Test an Email

Use an authorized Gmail or Google Workspace mailbox. Enable 2-Step Verification and create a dedicated Google app password at:

https://myaccount.google.com/apppasswords

Never enter the account's normal password.

```powershell
python results.py test
```

Enter the sender Gmail address and app password when prompted. Type `TEST` to confirm. This sends the first generated attachment only to the sender for review.

## Send Results

Start with a small limit:

```powershell
python results.py send --limit 5
```

Enter the sender Gmail address and app password, then type `SEND` to confirm.

Optional examples:

```powershell
python results.py send --limit 100 --delay 5
python results.py status
```

- `--limit` controls the maximum number of pending emails in this run.
- `--delay` is the seconds to wait between emails.

The tool maintains `history.sqlite` and skips seats already marked accepted. Live attempts are capped at 400 per rolling 24-hour period in this folder.

## Troubleshooting

- `Place exactly one combined PDF in pdfs.` - Put one PDF, and only one PDF, in `pdfs/`.
- `Use Seat No, Name and Email as the first row headings.` - Correct the worksheet headings.
- `Blocked with ... issues. See review/issues.txt` - Read `review/issues.txt`, then fix the workbook or source PDF and prepare again.
- `No live attempts recorded` - `status` is available only after a live `send` attempt.
- Gmail authentication fails - Verify 2-Step Verification, create a new app password, or ask IT for an approved Gmail relay or OAuth setup.

## Safety

- Sending is not performed by `prepare`.
- The private `test` sends only to the sender.
- Protect this folder and `history.sqlite` from unauthorized access.
- Keep backups of `history.sqlite`.
- Check bounces and Gmail sending limits before larger batches.
- Use a dedicated operator account and follow institutional privacy and retention policies.
