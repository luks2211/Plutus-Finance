# Smart Accounting - IT215 PIT (Python + Tkinter + SQLite)

## Run from source
1. Install Python 3.9+ (tick "Add Python to PATH").
2. `pip install -r requirements.txt`  (includes Pillow for the login-screen logo and statue)
3. `python smart_accounting.py`

## Build the .exe and the installer (Windows)
Double-click `build_exe.bat`.
* `dist\SmartAccounting.exe` - single-file program, just double-click.
* `installer\SmartAccountingSetup.exe` - real Setup wizard (Start Menu + desktop shortcut + uninstaller).
  Needs the free Inno Setup 6 installed first (https://jrsoftware.org/isdl.php). If it isn't installed, the
  batch file still builds the portable EXE and reports that the installer was skipped.

## Publish downloadable Windows builds on GitHub
1. Push this project to a GitHub repository. Keep `plutus_logo.png`, `statue.png`, and `SmartAccounting.ico`
   in the repository; the PyInstaller spec bundles them into the app.
2. In GitHub, make sure Actions are enabled for the repository.
3. Push a version tag, for example `git tag v1.0.0` followed by `git push origin v1.0.0`.
   The Windows workflow builds both downloads and attaches them to a GitHub Release for that tag.
4. Share the release page. Downloaders can choose `SmartAccountingSetup.exe` (installer) or
   `SmartAccounting.exe` (portable version). A manual workflow run also makes the files available as
   a downloadable Actions artifact.

The releases are unsigned, so Windows may show a SmartScreen warning. Signing the installer requires a
Windows code-signing certificate.

## How it starts
First screen = "Select a business": open, delete, or create a business (name, owner, period).
A sample business with full demo data is created on first run. Every business has its own database.
Data is stored in `%LOCALAPPDATA%\SmartAccounting` (survives reinstalling the app).
Use "Switch Business" (top right) or File > Switch Business to go back to the list.

## Supervisor PIN
Default `1234` (Settings tab). Needed to VOID posted records.

## Module map (for the Rating Sheet)
1 Chart of Accounts -> COATab, Accounting.add/update/delete_account
2 Transaction Input -> TransactionTab, Accounting.validate_entry/save_entry
3 General Journal   -> rep_journal          4 General Ledger -> rep_ledger
5 Unadjusted TB     -> rep_tb_unadjusted    6 Adjusting Entries -> AdjustTab, Accounting.save_adjustment
7 Adjusted TB       -> rep_tb_adjusted      8 Income Statement -> rep_income
Business selection  -> BusinessSelector, Registry

Database tables: accounts, journal_entries, journal_lines, adjustments, adjustment_lines, settings, audit_log.
Reports are computed from stored lines - never saved or hand-edited.
