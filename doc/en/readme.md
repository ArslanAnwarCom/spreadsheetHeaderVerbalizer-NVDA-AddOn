# Google Sheets Row Verbalizer for NVDA

**Author:** Arslan Anwar  
**Version:** 1.5.0  
**Compatibility:** NVDA 2024.1.0 to 2026.2.0+  
**Tested Application:** Google Sheets in Google Chrome and Chromium-based browsers (Brave, Microsoft Edge)

---

## Overview

When navigating Google Sheets with the NVDA screen reader, reading column headers during horizontal navigation is essential for context and efficiency.

Google Sheets natively provides an accessibility feature to announce headers on column changes:
> **Accessibility → Verbalize to screen reader → Verbalize row {N} on column changes**

Google Sheets **dynamically creates this option for whichever row your cursor currently occupies**. For example:
* When focused on **Row 1**, the menu offers: *"Verbalize row 1 on column changes"*.
* When focused on **Row 2**, the menu offers: *"Verbalize row 2 on column changes"*.
* When focused on **Row N**, the menu offers: *"Verbalize row N on column changes"*.

When enabled, Google Sheets changes the option to:
> **Stop verbalizing row {N}**

---

## Direct, Instant Activation (No Intermediate Stepping)

In version 1.5.0, the add-on activates the menu option **directly**:
* Instead of stepping down through intermediate menu items one-by-one (which caused NVDA to read each item along the way), the add-on uses Google Sheets' native keyboard accelerator (`w`) to **jump directly to the target option and trigger it instantly**.
* Activation completes in a fraction of a second with **zero intermediate chatter**.

---

## How It Works

The add-on operates **purely on-demand** via the keyboard shortcut **`NVDA+Shift+R`**:

1. **Enable Focused Row:**  
   - Move to any cell in the row you want announced (e.g. Row 1, Row 2, Row 4).
   - Press **`NVDA+Shift+R`**.
   - NVDA directly activates the option and announces:  
     `"Verbalize row {N} on column changes enabled."`

2. **Stop Verbalizing:**  
   - If row verbalization is active and you want to stop it:
   - Press **`NVDA+Shift+R`**.
   - NVDA directly presses the *"Stop verbalizing row {N}"* option and announces:  
     `"Stop verbalizing row {N} on column changes."`
   - It **stays stopped** permanently until you decide to enable it again.

3. **Switch Header Rows:**  
   - If Row 3 was enabled and you want to switch to Row 4:
     1. Move to Row 4 and press **`NVDA+Shift+R`** → Stops Row 3: *"Stop verbalizing row 3 on column changes."*
     2. Press **`NVDA+Shift+R`** again → Directly enables Row 4: *"Verbalize row 4 on column changes enabled."*

---

## Keyboard Commands

| Command | Description |
| :--- | :--- |
| `NVDA+Shift+R` | Toggles row verbalization: directly enables the focused row if off, or stops verbalizing if on, with instant execution and full spoken feedback. |

---

## Requirements

1. **NVDA:** Version 2024.1 or higher (tested on NVDA 2026.2).
2. **Browser:** Google Chrome, Brave, or Microsoft Edge.
3. **Screen Reader Support in Google Sheets:** Press `Ctrl+Alt+Z` once in Google Sheets if screen reader support is not already turned on.

---

## License

Distributed under the terms of the GNU General Public License v2 (or later).
