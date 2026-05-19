# Contributing

Thanks for helping improve the project.

## Development Checks

Before opening a pull request, run:

```powershell
Invoke-ScriptAnalyzer -Path .\ExchangeMailTrafficReport-OpenSource.ps1 -Severity Error
Invoke-Pester -Path .\Tests
```

## Review Expectations

- Keep PowerShell formatted and readable.
- Avoid silent changes to machine or user trust settings.
- Do not add credential storage.
- Keep tenant names, email addresses, and report data out of tests and screenshots.
- Update `README.md` or `CHANGELOG.md` when behavior changes.

## Pull Requests

Include:

- What changed
- Why it changed
- How it was tested
- Any security or admin-consent implications
