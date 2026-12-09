# Plutus Finance

Plutus Finance is a Windows desktop accounting application built with Python, Tkinter, and SQLite. It is an IT215 Accounting Principles project for recording business transactions and preparing accounting reports.

## Features

- Sign up and sign in with a local user account.
- Create and manage separate businesses and accounting periods.
- Maintain a chart of accounts.
- Record, review, edit, post, and search journal transactions.
- Record adjusting entries separately from original transactions.
- View the General Journal, General Ledger, Unadjusted Trial Balance, Adjusted Trial Balance, and Income Statement.
- Review the transaction audit trail and system activity log.
- Export reports as PDF, Excel, or CSV.
- Void posted records with supervisor authorization. Voided records remain in the audit trail and are excluded from reports.
- Use the Plutus logo and statue artwork on the sign-in screen.

## Run from source

Requirements: Windows and Python 3.9 or newer. The standard Windows Python installer includes Tkinter.

From PowerShell in the project folder:

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe smart_accounting.py
```

The application opens at the sign-in screen. Create a user account, then sign in to choose or create a business. On first run, the app creates a sample business with demo data if no business exists.

## Business data and supervisor PIN

Business databases and local user accounts are stored in `%LOCALAPPDATA%\SmartAccounting`, outside the installation folder, so reinstalling the app does not normally remove this data.

The default supervisor PIN is `1234`. Change it in **Settings**; it is required to void posted records.

## Build the Windows app

Double-click `build_exe.bat`. It installs the packages in `requirements.txt` and builds the single-file application:

```text
dist\SmartAccounting.exe
```

The build includes `plutus_logo.png`, `statue.png`, and `SmartAccounting.ico`. Keep those files in the project root.

To also build the setup wizard, install [Inno Setup 6](https://jrsoftware.org/isdl.php) and run `build_exe.bat` again. The installer is written to:

```text
installer\SmartAccountingSetup.exe
```

Without Inno Setup, the batch file still builds the portable EXE and skips the installer.

## Publish downloadable releases on GitHub

The repository includes a Windows GitHub Actions workflow at `.github/workflows/windows-release.yml`. It builds the portable EXE and installer when a version tag is pushed, then attaches both files to a GitHub Release.

After pushing your changes to the repository, create and push a version tag:

```powershell
git tag v1.0.0
git push origin v1.0.0
```

When the workflow finishes, find the downloads on the repository's **Releases** page. The portable EXE and installer are also available as workflow artifacts. A manual run from the **Actions** tab creates artifacts but does not publish a release.

For this repository, the GitHub project is [luks2211/Plutus-Finance](https://github.com/luks2211/Plutus-Finance).

Releases are unsigned, so Windows SmartScreen may show a warning. A Windows code-signing certificate is needed to sign the downloads.

## Accounting notes

Original transactions and adjusting entries are stored separately. Reports are calculated from stored journal lines rather than saved report totals. The app stores money as integer centavos and uses decimal arithmetic for calculations.
