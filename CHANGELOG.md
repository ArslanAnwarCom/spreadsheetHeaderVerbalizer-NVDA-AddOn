# Changelog

All notable changes to **Spreadsheet Header Verbalizer** are documented in this file.

## [1.0.2] - 2026-12-27

### Added
- **Column headers:** Press `NVDA + Shift + C` in Google Sheets or Microsoft Excel to have the current column announced whenever you move to another row. Press it again to stop. In Excel, the header column is remembered per workbook and worksheet, and can be used together with a header row.
- Inside Google Sheets and Excel, the header shortcuts now take priority when another add-on, such as Typing SFX, uses the same keys. Shortcuts changed in Input Gestures are respected.

### Changed
- Removed **Check for Spreadsheet Header Verbalizer updates...** from NVDA's Tools menu. Use **Check for updates now** in the add-on's settings panel, or assign a shortcut in Input Gestures.
- Update messages now use the same wording as the SoundClock, Typing SFX and VLC add-ons.

### Fixed
- **Microsoft Excel dates and numbers in narrow columns:** When a header didn't fit its column, Excel displayed `########` and NVDA spoke the number signs. The actual date or number is now spoken.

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
