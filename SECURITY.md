# Security Policy

## Supported Versions

Until the first tagged release is published, only the latest commit on the default branch is supported.

## Dependency Installation

The script may need the following local dependencies:

- NuGet package provider
- PowerShell Gallery registration
- `ExchangeOnlineManagement` PowerShell module

Runtime dependency changes are not performed silently. When a dependency is missing, the visible worker PowerShell window explains the change and requires the user to type `YES`.

The script does not change PSGallery to Trusted. Organizations that require offline or internally mirrored modules should install `ExchangeOnlineManagement` ahead of time from their approved source.

## Authentication

Authentication is handled by Microsoft Exchange Online PowerShell through `Connect-ExchangeOnline`. The script does not collect, store, or transmit credentials.

## Reporting Vulnerabilities

Please open a GitHub security advisory or contact the maintainer privately if the issue involves credentials, tenant data exposure, or a bypass of Microsoft 365 access controls.

For ordinary bugs, use the bug report issue template.
