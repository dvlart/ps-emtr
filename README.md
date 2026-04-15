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
- CSV export
- Suggested CSV output defaults to the current working directory
- Preview grid limited to `C1` and `C2`
- Single-script application for easy distribution

## Project Files

- `ExchangeMailTrafficReport-OpenSource.ps1`
  The open-source application script.
- `README.md`
  Project documentation.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7.4+
- Windows with WPF available
- Internet access to install the `ExchangeOnlineManagement` module if it is not already present
- Microsoft 365 / Exchange Online account with permission to run:
  - `Connect-ExchangeOnline`
  - `Get-MailTrafficSummaryReport`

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
3. You choose the report category and export path.
4. When you click `Run Report`, the script launches a second visible PowerShell process in worker mode.
5. The worker process:
   - checks PowerShell Gallery / NuGet prerequisites
   - installs or imports `ExchangeOnlineManagement` if needed
   - optionally disconnects existing Exchange Online sessions
   - opens the Exchange Online sign-in flow
   - runs `Get-MailTrafficSummaryReport`
   - exports `C1` and `C2` to CSV
6. The main UI reloads the CSV and shows the preview grid.

## Notes About Authentication

Authentication is intentionally performed in a separate PowerShell window.

This design helps with:

- Microsoft sign-in prompts not appearing inside desktop GUI apps
- hidden authentication dialogs
- session confusion when switching between company accounts

If the wrong account is suggested during sign-in, choose `Use another account`.

## Output

The exported CSV contains only:

- `C1`
- `C2`

This keeps the open-source edition simple and focused.

## Version

- `1.0.0`

## Author

- `dvlart`

## License

MIT
