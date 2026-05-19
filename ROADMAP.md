# Roadmap

This project currently targets a practical, GUI-first Exchange Online reporting workflow. The next maturity steps are intentionally small and reviewable.

## Near Term

- Publish signed, versioned GitHub releases.
- Add screenshots or a short demo GIF to the README.
- Expand Pester coverage around date handling, column fallback, and worker status files.
- Add sample CSV output with anonymized data.
- Document offline dependency installation for locked-down environments.

## Later

- Split the monolithic script into a PowerShell module with reusable functions.
- Add structured logging with a user-selectable log path.
- Add retry handling for transient Exchange Online/reporting failures.
- Publish a compatibility matrix for Windows, PowerShell, and ExchangeOnlineManagement versions.
- Consider signed scripts and checksum files for each release artifact.

## Non-Goals For Now

- Collecting telemetry.
- Storing credentials.
- Bypassing tenant admin consent, Exchange Online RBAC, or Microsoft sign-in policy.
