# -*- coding: UTF-8 -*-
# NVDA Add-on: Google Sheets & Excel Row Verbalizer
# Author: Arslan Anwar
# License: GNU General Public License v2 (or later)

"""
Microsoft Excel row-header verbalization support.

Provides the same intuitive workflow as Google Sheets:
- Pressing NVDA+Shift+R on any cell toggles verbalizing that row's headers
  whenever the user moves across columns.
- Pressing NVDA+Shift+C on any cell toggles verbalizing that column's headers
  whenever the user moves across rows.
- Works in both NVDA's legacy Excel COM mode and UIA mode.
- Persists header row and column settings per workbook and worksheet in NVDA's config directory.
"""

from dataclasses import dataclass
from datetime import datetime
import json
import os
from typing import Dict, Optional, Tuple

try:
    import api
    import controlTypes
    import globalVars
    import logHandler
    import ui
    _ = _ if "_" in dir() else lambda s: s
except ImportError:
    api = None
    controlTypes = None
    globalVars = None
    logHandler = type(
        "logHandler",
        (),
        {
            "log": type(
                "log",
                (),
                {
                    "info": lambda *a: None,
                    "debug": lambda *a: None,
                    "warning": lambda *a: None,
                    "error": lambda *a: None,
                },
            )
        },
    )
    ui = type("ui", (), {"message": lambda *a: None})
    _ = lambda s: s

try:
    import addonHandler
    addonHandler.initTranslation()
except ImportError:
    pass

from .verbalizer import debugLog, parseCellCoord, safeGet

EXCEL_APP_NAMES = frozenset({"excel"})


def _getRole(obj):
    return safeGet(obj, "role")


def _getNonCellRoles():
    if not controlTypes or not hasattr(controlTypes, "Role"):
        return frozenset()
    Role = controlTypes.Role
    roles = []
    for name in (
        "EDITABLETEXT",
        "MENUITEM",
        "MENUBAR",
        "POPUPMENU",
        "BUTTON",
        "TAB",
        "COMBOBOX",
        "LISTITEM",
        "TREEVIEWITEM",
        "TOOLBAR",
        "DIALOG",
    ):
        r = getattr(Role, name, None)
        if r is not None:
            roles.append(r)
    return frozenset(roles)


def isExcel(obj) -> bool:
    """Returns True if obj belongs to Microsoft Excel."""
    if not obj:
        return False
    appModule = safeGet(obj, "appModule")
    if not appModule:
        return False
    appName = safeGet(appModule, "appName", "")
    return isinstance(appName, str) and appName.lower() in EXCEL_APP_NAMES


def isExcelCell(obj) -> bool:
    """
    Returns True if obj represents an Excel worksheet cell (COM or UIA mode)
    and is NOT in cell-edit mode or a ribbon/menu/dialog control.
    """
    if not isExcel(obj):
        return False

    role = _getRole(obj)
    if role is not None and role in _getNonCellRoles():
        return False

    winClass = safeGet(obj, "windowClassName", "")
    if winClass == "EXCEL6":
        # EXCEL6 is the active cell-editing / formula-bar edit control.
        return False

    # 1. Explicit rowNumber / columnNumber (set by NVDA's ExcelCell in COM and UIA).
    rowNum = safeGet(obj, "rowNumber")
    colNum = safeGet(obj, "columnNumber")
    if isinstance(rowNum, int) and rowNum >= 1 and isinstance(colNum, int) and colNum >= 1:
        return True

    # 2. Direct COM Excel objects on the NVDAObject.
    if safeGet(obj, "excelCellObject") is not None or safeGet(obj, "excelWorksheetObject") is not None:
        return True

    # 3. cellCoordsText (e.g. "B4") when inside EXCEL7 grid.
    coordsText = safeGet(obj, "cellCoordsText", "")
    if coordsText:
        colLetter, rowParsed = parseCellCoord(str(coordsText))
        if colLetter and rowParsed:
            return True

    # 4. UIA GridItem inside EXCEL7.
    if winClass == "EXCEL7" and controlTypes and hasattr(controlTypes, "Role"):
        cellRoles = {
            getattr(controlTypes.Role, "TABLECELL", None),
            getattr(controlTypes.Role, "DATAITEM", None),
        }
        if role in cellRoles:
            return True

    return False


def _colNumberToLetter(col: int) -> str:
    """Converts a 1-based column index to Excel column letters (e.g. 1 -> 'A', 27 -> 'AA')."""
    letters = ""
    while col > 0:
        col, remainder = divmod(col - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def _colLetterToNumber(colStr: str) -> Optional[int]:
    """Converts Excel column letters (e.g. 'A' -> 1, 'AA' -> 27) to 1-based index."""
    if not colStr:
        return None
    total = 0
    for ch in colStr.upper():
        if not ("A" <= ch <= "Z"):
            return None
        total = total * 26 + (ord(ch) - ord("A") + 1)
    return total if total >= 1 else None


@dataclass
class ExcelCellInfo:
    """Normalized metadata for the currently focused Excel cell."""
    sheetKey: str
    row: int
    col: int
    worksheetObj: object = None


def _getExcelComApp():
    """Attempts to retrieve the active Excel.Application COM object."""
    try:
        import comtypes.client
        return comtypes.client.GetActiveObject("Excel.Application")
    except Exception:
        return None


def _getExcelWorksheetFromHwnd(hwnd: int):
    """
    Retrieves the Excel COM Worksheet object directly from an EXCEL7 window handle
    using oleacc AccessibleObjectFromWindow(OBJID_NATIVEOM = -16).
    Works even when NVDA is in UIA mode or GetActiveObject fails.
    """
    if not hwnd:
        return None
    try:
        import comtypes.automation
        import comtypes.client
        import oleacc

        OBJID_NATIVEOM = -16
        disp = oleacc.AccessibleObjectFromWindow(
            hwnd, OBJID_NATIVEOM, interface=comtypes.automation.IDispatch
        )
        excelWin = comtypes.client.dynamic.Dispatch(disp)
        ws = getattr(excelWin, "ActiveSheet", None)
        if ws is not None:
            return ws
    except Exception as e:
        debugLog(f"Excel: AccessibleObjectFromWindow failed for hwnd={hwnd}: {e}")
    return None


def _getCellValue(cell):
    """Returns the Value of an Excel COM cell. Range.Value takes an optional argument, so
    comtypes can hand back a NamedProperty that has to be called to get the value."""
    val = getattr(cell, "Value", None)
    if callable(val) or type(val).__name__ == "NamedProperty":
        try:
            val = val()
        except Exception:
            val = None
    return val


def _getOverflowedCellText(ws, cell) -> str:
    """
    Returns the text of a cell that Excel displays as "########".
    Excel does this when a date or number doesn't fit in the column, and Range.Text then holds
    the number signs too, so the text is built from the cell's value and number format instead.
    """
    value = safeGet(cell, "Value2")
    if isinstance(value, str):
        # The cell really contains number signs.
        return value.strip()
    if value is None:
        return ""
    try:
        text = ws.Application.WorksheetFunction.Text(value, cell.NumberFormatLocal)
        if isinstance(text, str) and text.strip():
            return text.strip()
    except Exception as e:
        debugLog(f"Excel: could not format an overflowed cell: {e}")
    value = _getCellValue(cell)
    if isinstance(value, datetime):
        text = f"{value:%A, %B} {value.day}, {value.year}"
        if value.hour or value.minute:
            text += f" {value:%H:%M}"
        return text
    return "" if value is None else str(value)


def _findUiaGridPattern(obj):
    """Walks up from obj to find a UIA GridPattern for fallback cell reading."""
    try:
        import UIAHandler
    except ImportError:
        return None

    curr = obj
    for _depth in range(8):
        if not curr:
            break
        uiaElem = safeGet(curr, "UIAElement")
        if uiaElem is not None:
            try:
                pattern = uiaElem.GetCurrentPattern(UIAHandler.UIA_GridPatternId)
                if pattern:
                    return pattern.QueryInterface(UIAHandler.IUIAGridPattern)
            except Exception:
                pass
        curr = safeGet(curr, "parent")
    return None


def _getDefaultConfigPath() -> str:
    if globalVars and getattr(globalVars, "appArgs", None):
        cfgDir = getattr(globalVars.appArgs, "configPath", None)
        if cfgDir:
            return os.path.join(cfgDir, "spreadsheetHeaderVerbalizer_excel.json")
    return os.path.join(os.path.expanduser("~"), ".spreadsheetHeaderVerbalizer_excel.json")


# Key in the settings file that holds the header columns. Header rows are stored at the top
# level, as in earlier versions. Sheet keys always contain "::", so they can't clash with it.
COLUMN_RULES_KEY = "headerColumns"


def _validRules(data) -> Dict[str, int]:
    if not isinstance(data, dict):
        return {}
    return {
        str(k): v
        for k, v in data.items()
        if isinstance(v, int) and not isinstance(v, bool) and v >= 1
    }


class ExcelRowVerbalizer:
    """
    Manages per-sheet header row and header column settings for MS Excel, and announces
    the header row's cell on column changes and the header column's cell on row changes.
    """

    def __init__(self, configPath: Optional[str] = None):
        self._configPath = configPath or _getDefaultConfigPath()
        self._rules: Dict[str, int] = {}
        self._columnRules: Dict[str, int] = {}
        # (sheetKey, column) and (sheetKey, row) of the last focused cell.
        self._lastPos: Optional[Tuple[str, int]] = None
        self._lastRow: Optional[Tuple[str, int]] = None
        self._loadRules()

    def _loadRules(self):
        try:
            if os.path.isfile(self._configPath):
                with open(self._configPath, "r", encoding="utf-8") as f:
                    data = json.load(f)
                self._rules = _validRules(data)
                if isinstance(data, dict):
                    self._columnRules = _validRules(data.get(COLUMN_RULES_KEY))
        except Exception as e:
            debugLog(f"Excel: failed to load rules: {e}")
            self._rules = {}
            self._columnRules = {}

    def _saveRules(self):
        try:
            parentDir = os.path.dirname(self._configPath)
            if parentDir and not os.path.isdir(parentDir):
                os.makedirs(parentDir, exist_ok=True)
            data = dict(self._rules)
            if self._columnRules:
                data[COLUMN_RULES_KEY] = self._columnRules
            with open(self._configPath, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
        except Exception as e:
            debugLog(f"Excel: failed to save rules: {e}")

    def hasAnyRules(self) -> bool:
        return bool(self._rules or self._columnRules)

    def getHeaderRow(self, sheetKey: str) -> Optional[int]:
        return self._rules.get(sheetKey)

    def getHeaderColumn(self, sheetKey: str) -> Optional[int]:
        return self._columnRules.get(sheetKey)

    def getCellInfo(self, obj) -> Optional[ExcelCellInfo]:
        """Extracts workbook/sheet key and 1-based (row, col) from an Excel cell object."""
        if not isExcelCell(obj):
            return None

        row = None
        col = None
        ws = safeGet(obj, "excelWorksheetObject")

        sheetName = ""
        wbName = ""

        # 1. Try direct COM worksheet object attached to NVDA's ExcelCell,
        # or retrieve it via AccessibleObjectFromWindow on the EXCEL7 window handle.
        if ws is None:
            hwnd = safeGet(obj, "windowHandle")
            if hwnd:
                ws = _getExcelWorksheetFromHwnd(hwnd)

        if ws is not None:
            try:
                sheetName = str(ws.Name)
                wb = ws.Parent
                wbName = str(getattr(wb, "FullName", "") or getattr(wb, "Name", ""))
            except Exception:
                pass

        # 2. Try parsing cellCoordsText or object name (e.g. "A1", "B4") first,
        # because UIA rowNumber / GridItem.CurrentRow can be offset by 1 due to column header rows.
        coordSource = safeGet(obj, "cellCoordsText", "") or safeGet(obj, "name", "")
        colLetter, parsedRow = parseCellCoord(str(coordSource))
        parsedCol = _colLetterToNumber(colLetter) if colLetter else None
        if parsedRow and parsedCol:
            row = parsedRow
            col = parsedCol

        # 3. Try active Excel COM object for workbook/sheet/coords (works in both COM and UIA mode).
        if not wbName or not sheetName or not (isinstance(row, int) and isinstance(col, int)):
            excelApp = _getExcelComApp()
            if excelApp is not None:
                try:
                    activeWb = excelApp.ActiveWorkbook
                    activeWs = excelApp.ActiveSheet
                    if activeWb is not None and not wbName:
                        wbName = str(getattr(activeWb, "FullName", "") or getattr(activeWb, "Name", ""))
                    if activeWs is not None:
                        if not sheetName:
                            sheetName = str(activeWs.Name)
                        if ws is None:
                            ws = activeWs
                    activeCell = excelApp.ActiveCell
                    if activeCell is not None:
                        if not (isinstance(row, int) and row >= 1):
                            row = int(activeCell.Row)
                        if not (isinstance(col, int) and col >= 1):
                            col = int(activeCell.Column)
                except Exception:
                    pass

        # 4. Fallback to NVDA's rowNumber / columnNumber attributes.
        if not (isinstance(row, int) and row >= 1 and isinstance(col, int) and col >= 1):
            attrRow = safeGet(obj, "rowNumber")
            attrCol = safeGet(obj, "columnNumber")
            if isinstance(attrRow, int) and attrRow >= 1 and isinstance(attrCol, int) and attrCol >= 1:
                row = attrRow
                col = attrCol

        # 5. Last resort: UIA GridItemPattern if row/col still missing.
        if not (isinstance(row, int) and row >= 1 and isinstance(col, int) and col >= 1):
            uiaElem = safeGet(obj, "UIAElement")
            if uiaElem is not None:
                try:
                    import UIAHandler
                    gridItem = uiaElem.GetCurrentPattern(
                        UIAHandler.UIA_GridItemPatternId
                    ).QueryInterface(UIAHandler.IUIAGridItemPattern)
                    row = int(gridItem.CurrentRow) + 1
                    col = int(gridItem.CurrentColumn) + 1
                except Exception:
                    pass

        if not (isinstance(row, int) and row >= 1 and isinstance(col, int) and col >= 1):
            return None

        # Fallback sheetKey using window title if COM workbook/sheet was unavailable.
        if not wbName:
            fg = api.getForegroundObject() if api is not None else None
            root = safeGet(obj, "rootNVDAObject")
            wbName = str(
                safeGet(fg, "name", "") or safeGet(root, "name", "") or "ExcelWorkbook"
            ).strip()
        if not sheetName:
            parent = safeGet(obj, "parent")
            sheetName = str(safeGet(parent, "name", "") or "Sheet").strip()

        sheetKey = f"{wbName}::{sheetName}"
        return ExcelCellInfo(sheetKey=sheetKey, row=row, col=col, worksheetObj=ws)

    def getHeaderCellText(self, obj, info: ExcelCellInfo, headerRow: int) -> str:
        """Reads the text of the header row's cell in the focused cell's column."""
        return self._getCellText(obj, info, headerRow, info.col)

    def getColumnHeaderCellText(self, obj, info: ExcelCellInfo, headerCol: int) -> str:
        """Reads the text of the header column's cell in the focused cell's row."""
        return self._getCellText(obj, info, info.row, headerCol)

    def _getCellText(self, obj, info: ExcelCellInfo, row: int, col: int) -> str:
        """Reads the text of cell (row, col) on the focused cell's sheet from COM or UIA."""
        # 1. Try COM Worksheet.Cells(row, col).Text / .Value
        ws = info.worksheetObj
        if ws is not None:
            try:
                cell = ws.Cells(row, col)
                text = getattr(cell, "Text", None)
                if isinstance(text, str) and text.strip():
                    text = text.strip()
                    if set(text) == {"#"}:
                        text = _getOverflowedCellText(ws, cell) or text
                    return text
                val = _getCellValue(cell)
                if isinstance(val, (str, int, float, bool)) and str(val).strip():
                    return str(val).strip()
                return ""
            except Exception:
                pass

        # 2. Try UIA GridPattern.GetItem with dynamic row/col offset from the focused cell
        gridPattern = _findUiaGridPattern(obj)
        if gridPattern is not None:
            try:
                uiaRow = row - 1
                uiaCol = col - 1
                uiaElem = safeGet(obj, "UIAElement")
                if uiaElem is not None:
                    try:
                        import UIAHandler
                        gridItem = uiaElem.GetCurrentPattern(
                            UIAHandler.UIA_GridItemPatternId
                        ).QueryInterface(UIAHandler.IUIAGridItemPattern)
                        rowOffset = int(gridItem.CurrentRow) - info.row
                        colOffset = int(gridItem.CurrentColumn) - info.col
                        uiaRow = row + rowOffset
                        uiaCol = col + colOffset
                    except Exception:
                        pass
                if uiaRow >= 0 and uiaCol >= 0:
                    item = gridPattern.GetItem(uiaRow, uiaCol)
                    if item is not None:
                        try:
                            import UIAHandler
                            valPat = item.GetCurrentPattern(
                                UIAHandler.UIA_ValuePatternId
                            ).QueryInterface(UIAHandler.IUIAValuePattern)
                            valText = getattr(valPat, "CurrentValue", "") or ""
                            if str(valText).strip():
                                return str(valText).strip()
                        except Exception:
                            pass
                        name = getattr(item, "CurrentName", "") or ""
                        if str(name).strip():
                            return str(name).strip()
            except Exception:
                pass

        return ""

    def toggleRowVerbalization(self, obj) -> bool:
        """
        Toggles row verbalization on column changes for the active Excel sheet.
        Returns True if enabled, False if stopped or not in a cell.
        """
        info = self.getCellInfo(obj)
        if not info:
            ui.message(_("Not in an Excel worksheet cell."))
            return False

        existingRow = self._rules.get(info.sheetKey)
        if existingRow is not None:
            del self._rules[info.sheetKey]
            self._saveRules()
            self._rememberPosition(info)
            debugLog(f"Excel: stopped verbalizing row {existingRow} for {info.sheetKey}")
            ui.message(_(f"Stop verbalizing row {existingRow} on column changes."))
            return False

        self._rules[info.sheetKey] = info.row
        self._saveRules()
        self._rememberPosition(info)
        debugLog(f"Excel: enabled verbalizing row {info.row} for {info.sheetKey}")
        ui.message(_(f"Verbalize row {info.row} on column changes enabled."))
        return True

    def toggleColumnVerbalization(self, obj) -> bool:
        """
        Toggles column verbalization on row changes for the active Excel sheet.
        Returns True if enabled, False if stopped or not in a cell.
        """
        info = self.getCellInfo(obj)
        if not info:
            ui.message(_("Not in an Excel worksheet cell."))
            return False

        existingCol = self._columnRules.pop(info.sheetKey, None)
        if existingCol is None:
            self._columnRules[info.sheetKey] = info.col
        self._saveRules()
        self._rememberPosition(info)

        if existingCol is not None:
            letters = _colNumberToLetter(existingCol)
            debugLog(f"Excel: stopped verbalizing column {letters} for {info.sheetKey}")
            ui.message(_("Stop verbalizing column {column} on row changes.").format(column=letters))
            return False

        letters = _colNumberToLetter(info.col)
        debugLog(f"Excel: enabled verbalizing column {letters} for {info.sheetKey}")
        ui.message(_("Verbalize column {column} on row changes enabled.").format(column=letters))
        return True

    def _rememberPosition(self, info: ExcelCellInfo):
        self._lastPos = (info.sheetKey, info.col)
        self._lastRow = (info.sheetKey, info.row)

    def handleGainFocus(self, obj):
        """
        Called on focus changes in Excel. Announces the configured header row's cell when moving
        to a different column, and the configured header column's cell when moving to a different
        row. A header is not repeated while the focus is on the header row or column itself.
        """
        if not self.hasAnyRules() or not isExcel(obj):
            return

        info = self.getCellInfo(obj)
        if not info:
            debugLog(
                f"Excel gainFocus: getCellInfo returned None (role={safeGet(obj, 'role')}, "
                f"winClass={safeGet(obj, 'windowClassName')}, name={safeGet(obj, 'name')!r})"
            )
            return

        columnChanged = self._lastPos != (info.sheetKey, info.col)
        rowChanged = self._lastRow != (info.sheetKey, info.row)
        self._rememberPosition(info)

        headerRow = self._rules.get(info.sheetKey)
        if headerRow is not None and columnChanged and info.row != headerRow:
            self._announceHeader(self.getHeaderCellText(obj, info, headerRow), headerRow, info.col, info)

        headerCol = self._columnRules.get(info.sheetKey)
        if headerCol is not None and rowChanged and info.col != headerCol:
            self._announceHeader(self.getColumnHeaderCellText(obj, info, headerCol), info.row, headerCol, info)

    def _announceHeader(self, text: str, row: int, col: int, info: ExcelCellInfo):
        if text:
            debugLog(f"Excel: announcing header '{text}' (row {row}, col {col})")
            ui.message(text)
        else:
            debugLog(
                f"Excel gainFocus: empty header text for row={row}, col={col}, "
                f"sheetKey={info.sheetKey!r}, hasWs={info.worksheetObj is not None}"
            )
