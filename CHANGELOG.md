# Changelog

All notable changes to this project will be documented in this file.

The format follows Keep a Changelog, and this project uses semantic versioning once tags/releases are published.

## [Unreleased]

### Added

- Pester static tests for PowerShell parsing, WPF control presence, and dependency-install safety checks.
- GitHub Actions workflow for PSScriptAnalyzer and Pester.
- GitHub issue templates for bugs and feature requests.
- Roadmap and security policy documentation.

### Changed

- Dependency installation now requires explicit user approval in the visible worker window.
- PSGallery registration is explained and prompted when missing.
- PSGallery trust policy is no longer changed by the script.
- `ExchangeOnlineManagement` installs are constrained to a minimum supported version.

### Fixed

- Added a guard test to catch an empty or missing WPF XAML block before release.
