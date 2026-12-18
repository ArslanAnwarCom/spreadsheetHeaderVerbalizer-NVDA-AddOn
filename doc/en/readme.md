# Spreadsheet Header Verbalizer for NVDA

**Author:** Arslan Anwar  
**Version:** 1.0.1  
**Compatibility:** NVDA 2024.1 to 2026.3+  
**Supported Apps:** Google Sheets (Chrome, Brave, Edge) & Microsoft Excel (COM and UIA modes)

---

## Overview

**Spreadsheet Header Verbalizer** provides one consistent shortcut (**`NVDA+Shift+R`**) to toggle row header verbalization on column changes in both **Google Sheets** and **Microsoft Excel**.

* **Google Sheets:** Directly activates *"Verbalize row {N} on column changes"* / *"Stop verbalizing row {N}"* using Google Sheets' native keyboard accelerator (`w`) with zero intermediate menu chatter.
* **Microsoft Excel:** Works in both **UI Automation (UIA)** and **COM** modes, announces the header cell **before** the focused cell when moving across columns, and remembers your header row per workbook and worksheet across sessions.
* **GitHub Auto-Updater:** Checks GitHub Releases automatically every 24 hours and manually via **NVDA Menu → Tools → Check for Spreadsheet Header Verbalizer updates...**.

---

## Keyboard Commands

| Command | Description |
| :--- | :--- |
| `NVDA+Shift+R` | Toggles row header verbalization on column changes in Google Sheets and Microsoft Excel. |

*(Outside supported browsers and Microsoft Excel, `NVDA+Shift+R` is passed through untouched.)*

---

## How It Works

1. Focus any cell in the row you want announced (e.g., Row 1 or Row 4).
2. Press **`NVDA+Shift+R`** → NVDA announces: `"Verbalize row {N} on column changes enabled."`
3. Move Left/Right across columns to hear the header cell before the focused cell.
4. Press **`NVDA+Shift+R`** again → NVDA announces: `"Stop verbalizing row {N} on column changes."`

---

## License

Distributed under the terms of the GNU General Public License v2 (or later).
