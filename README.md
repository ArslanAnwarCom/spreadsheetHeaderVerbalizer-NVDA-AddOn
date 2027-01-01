# Spreadsheet Header Verbalizer for NVDA

**Add-on ID:** `spreadsheetHeaderVerbalizer`  
**Author:** Arslan Anwar  
**Version:** 1.0.2  
**Compatibility:** NVDA 2024.1 to 2026.3+  
**Supported Apps:** Google Sheets (Chrome, Brave, Edge) & Microsoft Excel (COM and UIA modes)

---

## Overview

**Spreadsheet Header Verbalizer** gives NVDA users the same two shortcuts in both **Google Sheets** and **Microsoft Excel**: **`NVDA + Shift + R`** toggles row header verbalization on column changes, and **`NVDA + Shift + C`** toggles column header verbalization on row changes.

* **In Google Sheets:** Uses Google Sheets' native Accessibility menu accelerators (`w` and `u`) to directly enable or stop *"Verbalize row {N} on column changes"* or *"Verbalize column {X} on row changes"* for your currently focused cell, with zero intermediate menu chatter.
* **In Microsoft Excel:** Works in both **UI Automation (UIA)** and **COM** modes, announces the header cell **before** the focused cell when moving across columns or rows, and remembers your header row and column per workbook and worksheet across sessions. Dates and numbers in headers that don't fit their column are read properly instead of as number signs.
* **Built-in GitHub Auto-Updater:** Automatically checks GitHub Releases when NVDA starts (and manually from the **Spreadsheet Header Verbalizer** category in NVDA's Settings) to download and install new `.nvda-addon` updates.

---

## Usage

### Toggle Row Header Verbalization (`NVDA + Shift + R`)

1. **Enable for the Focused Row:**
   * Focus any cell in the row you want announced (for example, Row 1 or Row 4).
   * Press **`NVDA + Shift + R`**.
   * NVDA announces: `"Verbalize row {N} on column changes enabled."`
   * Moving left or right across columns will now announce that row's header before the focused cell.

2. **Stop Verbalizing:**
   * Press **`NVDA + Shift + R`** again anywhere in the sheet.
   * NVDA announces: `"Stop verbalizing row {N} on column changes."`

3. **Switch Header Rows:**
   * Move to the new header row, press **`NVDA + Shift + R`** once to stop the previous row, then press **`NVDA + Shift + R`** again to enable the new row.

### Toggle Column Header Verbalization (`NVDA + Shift + C`)

1. Focus any cell in the column you want announced (for example, Column A with names).
2. Press **`NVDA + Shift + C`**. NVDA announces: `"Verbalize column A on row changes enabled."`
3. Move up or down across rows to hear that column's cell before the focused cell.
4. Press **`NVDA + Shift + C`** again to stop.

Row and column headers can be on at the same time.

*(Outside supported browsers and Microsoft Excel, `NVDA + Shift + R` is passed through untouched. `NVDA + Shift + C` is passed through everywhere except Google Sheets and Microsoft Excel.)*

Inside Google Sheets and Excel, these shortcuts take priority when another add-on, such as Typing SFX, uses the same keys. Shortcuts you change in Input Gestures are respected.

---

## Commands & Menu Items

| Command / Location | Description |
| :--- | :--- |
| `NVDA + Shift + R` | Toggles row header verbalization on column changes in Google Sheets and Microsoft Excel. |
| `NVDA + Shift + C` | Toggles column header verbalization on row changes in Google Sheets and Microsoft Excel. |
| **NVDA Menu → Preferences → Settings → Spreadsheet Header Verbalizer → Check for updates now** | Manually checks GitHub Releases for a newer version and installs it if available. |
| **NVDA Menu → Preferences → Settings → Spreadsheet Header Verbalizer → Automatically check for updates when NVDA starts** | Turns automatic update checks on or off. |
| *Input Gestures → Google Sheets and Excel* | Allows assigning a custom shortcut to check for updates. |

---

## Installation

1. Download the latest `spreadsheetHeaderVerbalizer-*.nvda-addon` file from the [Releases](https://github.com/ArslanAnwarCom/spreadsheetHeaderVerbalizer-NVDA-AddOn/releases) page.
2. Open the `.nvda-addon` file and confirm installation in NVDA, then restart NVDA.

---

## Building & Testing from Source

```powershell
# Run unit tests
python -m unittest discover tests

# Build the .nvda-addon package into Bin and delete older packages from it
.\build_addon.ps1
```

---

## License

See [LICENSE](LICENSE) for details.
