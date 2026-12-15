# Changelog

All notable changes to CAMIS Marks are listed here.
Adding a new version heading on `main` publishes a Windows release automatically.

## [2.1.0] - 2026-12-15

### Added
- Several Excel files can be added together for subjects with more than one assignment. Marks and maximums are summed per student (7/10 + 15/20 = 22/30), then converted to the CAMIS column as usual.
- Students missing from one of the files get 0 for that assignment and are listed before filling.
- One-click updates: the app checks GitHub for a new release and installs it with a single click, then reopens. Downloads are verified with the SHA-256 checksum published by GitHub.

### Changed
- Reports list every Excel file used.
- The installer replaces the old program files cleanly when updating.

### Note
- Installs of 2.0.0 cannot update themselves. Install 2.1.0 once by hand; later versions arrive through the app.

## [2.0.0] - 2026-11-21

### Added
- New desktop app with a three-step flow: choose the file, open CAMIS, fill marks.
- Review screen before typing, with assessment column choice and mark conversion preview.
- Optional replacement of marks that already differ in CAMIS.
- Native Windows notifications and taskbar flashing when the page is found, marks are done, or something needs attention.
- Recent Excel files shortcut and drag and drop.
- Reports saved to `Documents\CAMIS Reports`.
- Windows installer built by GitHub Actions.

### Changed
- Engine planning logic shared between the app and the command line tool.

## [1.0.0] - 2026-10-21

### Added
- Command line tool that reads a CAMIS / Urubuto export and types the marks into CAMIS.
