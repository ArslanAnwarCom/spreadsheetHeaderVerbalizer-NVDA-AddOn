# Changelog

All notable changes to **Spreadsheet Header Verbalizer** are documented in this file.

## [1.0.1] - 2026-12-18

### Added
- **Upgraded GitHub Auto-Updater:**
  - Added **Spreadsheet Header Verbalizer** settings panel in NVDA Settings (`Automatically check for updates when NVDA starts` and `Check for updates now`).
  - Added accessible `UpdateAvailableDialog` displaying installed vs. latest version, release notes, **Update Now**, **Open Release Page**, **Skip This Version**, and **Remind Me Later**.
  - Added cancellable `wx.ProgressDialog` during `.nvda-addon` downloads, automatic bundle validation, legacy add-on cleanup, and NVDA restart prompt.
  - Persists `autoCheckUpdates`, `lastUpdateCheck`, and `skippedVersion` in NVDA's `config.conf["spreadsheetHeaderVerbalizer"]`.

### Fixed
- **Microsoft Excel empty header cells:** Fixed an issue where moving across columns with an empty header cell caused NVDA to speak `<comtypes.client.lazybind.NamedProperty object at 0x...>`. Empty header cells now cleanly return an empty string and announce nothing.

## [1.0.0] - 2026-12-18

### Added
- Renamed add-on ID to `spreadsheetHeaderVerbalizer` (*Spreadsheet Header Verbalizer*) for both Google Sheets and Microsoft Excel.
- **Google Sheets support:** Direct, instant toggling of *"Verbalize row {N} on column changes"* / *"Stop verbalizing row {N}"* via `NVDA + Shift + R` using native keyboard accelerators.
- **Microsoft Excel support:** Toggles row header announcements on column changes via `NVDA + Shift + R` in both UI Automation (UIA) and COM modes, announcing the header cell before the focused cell with persistent per-workbook/sheet memory.
- Initial GitHub Releases auto-updater and Tools menu / Input Gestures integration.
