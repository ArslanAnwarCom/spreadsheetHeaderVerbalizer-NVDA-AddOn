# Spreadsheet Header Verbalizer for NVDA

**Author:** Arslan Anwar  
**Version:** 1.0.2  
**Compatibility:** NVDA 2024.1 to 2026.3+  
**Supported Apps:** Google Sheets (Chrome, Brave, Edge) & Microsoft Excel (COM and UIA modes)

---

## Overview

**Spreadsheet Header Verbalizer** provides the same two shortcuts in both **Google Sheets** and **Microsoft Excel**: **`NVDA+Shift+R`** toggles row header verbalization on column changes, and **`NVDA+Shift+C`** toggles column header verbalization on row changes.

* **Google Sheets:** Directly activates *"Verbalize row {N} on column changes"* / *"Stop verbalizing row {N}"* using Google Sheets' native keyboard accelerators (`w` for rows, `u` for columns) with zero intermediate menu chatter.
* **Microsoft Excel:** Works in both **UI Automation (UIA)** and **COM** modes, announces the header cell **before** the focused cell when moving across columns or rows, and remembers your header row and column per workbook and worksheet across sessions. Dates and numbers in headers that don't fit their column are read properly instead of as number signs.
* **GitHub Auto-Updater:** Checks GitHub Releases automatically when NVDA starts and manually via **NVDA Menu → Preferences → Settings → Spreadsheet Header Verbalizer → Check for updates now**. You can turn automatic checks off in the same place.

---

## Keyboard Commands

| Command | Description |
| :--- | :--- |
| `NVDA+Shift+R` | Toggles row header verbalization on column changes in Google Sheets and Microsoft Excel. |
| `NVDA+Shift+C` | Toggles column header verbalization on row changes in Google Sheets and Microsoft Excel. |

*(Outside supported browsers and Microsoft Excel, `NVDA+Shift+R` is passed through untouched. `NVDA+Shift+C` is passed through everywhere except Google Sheets and Microsoft Excel.)*

Inside Google Sheets and Excel, these shortcuts take priority when another add-on, such as Typing SFX, uses the same keys. Shortcuts you change in Input Gestures are respected.

You can change these shortcuts, or assign one to check for updates, in **NVDA Menu → Preferences → Input gestures**, under **Google Sheets and Excel**.

---

## How It Works

1. Focus any cell in the row you want announced (e.g., Row 1 or Row 4).
2. Press **`NVDA+Shift+R`** → NVDA announces: `"Verbalize row {N} on column changes enabled."`
3. Move Left/Right across columns to hear the header cell before the focused cell.
4. Press **`NVDA+Shift+R`** again → NVDA announces: `"Stop verbalizing row {N} on column changes."`

For column headers, press **`NVDA+Shift+C`** in the column you want announced (e.g., Column A), then move Up/Down across rows. Press it again to stop. Row and column headers can be on at the same time.

---

## License

Distributed under the terms of the GNU General Public License v2 (or later).
