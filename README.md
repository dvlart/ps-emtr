# Exchange Mail Traffic Report

Open-source PowerShell desktop tool for running Exchange Online mail traffic reports, previewing the result, and exporting it to CSV.

The app is written as a single-file WPF PowerShell script and uses a separate visible PowerShell worker window for Exchange Online authentication. This avoids the common problem where the Microsoft sign-in prompt gets hidden or fails to appear inside a GUI host.

## Features

- Fullscreen WPF desktop interface
- Previous business week selected by default
- Week navigation with back and forward controls
- Exchange Online sign-in in a separate visible PowerShell window
- Optional User Principal Name field for targeting a specific sign-in account
- Optional forced reconnect to clear existing Exchange Online sessions
- Checkbox-based export column selector with `C1` and `C2` selected by default
- Automatic fallback to available columns if selected columns are not returned by the report
- CSV export
- Suggested CSV output defaults to the current working directory
- Preview grid reflects the selected export columns
- Explicit prompts before installing missing PowerShell dependencies
- Does not silently change PSGallery trust policy
- Single-script application for easy distribution

## Project Files

- `ExchangeMailTrafficReport-OpenSource.ps1`
  The open-source application script.
- `README.md`
  Project documentation.
- `Tests/ExchangeMailTrafficReport.Static.Tests.ps1`
  Pester quality gates for syntax, WPF controls, and dependency-install safety.
- `CHANGELOG.md`
  Release history and unreleased changes.
- `ROADMAP.md`
  Planned production-readiness improvements.
- `SECURITY.md`
  Security posture and vulnerability reporting guidance.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7.4+
- Windows with WPF available
- `ExchangeOnlineManagement` 3.4.0 or newer
- Internet access to install missing dependencies, unless your organization installs them offline first
- Microsoft 365 / Exchange Online account with permission to run:
  - `Connect-ExchangeOnline`
  - `Get-MailTrafficSummaryReport`

## Dependency and Security Behavior

The script does not auto-trust PSGallery.

If a required dependency is missing, the visible worker PowerShell window explains the exact change and asks you to type `YES` before continuing. This applies to:

- installing the NuGet package provider
- registering the default PSGallery repository if it is missing
- installing `ExchangeOnlineManagement` for the current user

Enterprise or locked-down environments can preinstall dependencies from an approved internal source:

```powershell
Install-Module -Name ExchangeOnlineManagement -MinimumVersion 3.4.0 -Scope CurrentUser
```

If PSGallery is registered but untrusted, the script leaves that trust policy unchanged.

## Permissions

The signed-in account must have sufficient Exchange reporting permissions. If `Get-MailTrafficSummaryReport` is not available after sign-in, the account likely needs one of the appropriate Exchange Online admin or reporting roles.

## Usage

Run the application in PowerShell:

```powershell
.\ExchangeMailTrafficReport-OpenSource.ps1
```

Or simply _right click_ on the file and select _Run with PowerShell_

## How It Works

1. The WPF UI opens in fullscreen mode.
2. The default date range is set to the previous business week, Monday to Friday.
3. You choose the report category, export columns, and export path.
4. When you click `Run Report`, the script launches a second visible PowerShell process in worker mode.
5. The worker process:
   - checks PowerShell Gallery / NuGet prerequisites
   - asks before installing or registering anything that is missing
   - imports `ExchangeOnlineManagement` 3.4.0 or newer
   - optionally disconnects existing Exchange Online sessions
   - opens the Exchange Online sign-in flow
   - runs `Get-MailTrafficSummaryReport`
   - exports the selected columns to CSV
   - falls back to available columns if the selected ones are not present in the returned report
6. The main UI reloads the CSV and shows the preview grid.

## Notes About Authentication

Authentication is intentionally performed in a separate PowerShell window.

This design helps with:

- Microsoft sign-in prompts not appearing inside desktop GUI apps
- hidden authentication dialogs
- session confusion when switching between company accounts

If the wrong account is suggested during sign-in, choose `Use another account`.

## Output

By default the exported CSV contains:

- `C1`
- `C2`

You can change the selected export columns in the UI. If a selected column is not available for the chosen report output, the app falls back gracefully and shows the columns it actually exported.

## Development

Run static checks and tests locally with:

```powershell
Invoke-ScriptAnalyzer -Path .\ExchangeMailTrafficReport-OpenSource.ps1 -Severity Error
Invoke-Pester -Path .\Tests
```

GitHub Actions runs the same style of checks on pull requests.

## Project Maturity

This is still a compact single-file utility, but the repository now includes the basics expected by admins evaluating public tooling:

- readable formatted PowerShell
- explicit dependency consent
- CI configuration
- Pester static tests
- issue templates
- changelog
- roadmap
- security policy

See `ROADMAP.md` for the next steps toward signed, versioned releases and a modular PowerShell project layout.

## Version

- `1.0.0`

## Author

- `dvlart`

## License

MIT
