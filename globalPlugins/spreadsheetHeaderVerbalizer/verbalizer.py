# -*- coding: UTF-8 -*-
# NVDA Add-on: Google Sheets Row 1 Verbalizer
# Author: Arslan Anwar
# License: GNU General Public License v2 (or later)

import re
from datetime import datetime
from typing import Optional, List

try:
    import addonHandler
    import api
    import controlTypes
    import core
    import keyboardHandler
    import logHandler
    import ui
    addonHandler.initTranslation()
except ImportError:
    addonHandler = None
    api = None
    controlTypes = None
    core = None
    keyboardHandler = None
    logHandler = type("logHandler", (), {"log": type("log", (), {"info": lambda *a: None, "debug": lambda *a: None, "warning": lambda *a: None, "error": lambda *a: None})})
    ui = None
    _ = lambda s: s

# Supported browser application module names
BROWSER_APP_NAMES = frozenset({
    "chrome",
    "googlechrome",
    "chromium",
    "brave",
    "msedge",
    "edge",
    "vivaldi",
    "opera",
    "firefox"
})
CHROME_APP_NAMES = BROWSER_APP_NAMES

# Regular expressions for identifying Google Sheets accessibility menu items
RE_VERBALIZE_SUBMENU = re.compile(
    r"verbalize(\s+to\s+screen\s+reader)?",
    re.IGNORECASE
)

# Matches enabled state: "Stop verbalizing row 1", "Stop verbalizing row 2", etc.
RE_ROW_STOP = re.compile(
    r"stop\s+verbalizing\s+(the\s+)?row(\s+(\d+))?",
    re.IGNORECASE
)

# Matches disabled state: "Verbalize row 1 on column changes", "Verbalize row 2 on column changes", etc.
RE_ROW_START = re.compile(
    r"verbalize\s+(the\s+)?row\s+(\d+)(\s+on\s+column\s+changes)?",
    re.IGNORECASE
)

# Matches enabled state: "Stop verbalizing column A", "Stop verbalizing column B", etc.
RE_COLUMN_STOP = re.compile(
    r"stop\s+verbalizing\s+(?:the\s+)?column(?:\s+([A-Z]{1,3})\b)?",
    re.IGNORECASE
)

# Matches disabled state: "Verbalize column A on row changes", etc.
# "on row changes" is required: the same submenu has a one-off "Verbalize column" command,
# whose accelerator letter ("Verbalize column l") would otherwise look like a column.
RE_COLUMN_START = re.compile(
    r"verbalize\s+(?:the\s+)?column\s+([A-Z]{1,3})\s+on\s+row\s+changes",
    re.IGNORECASE
)

# Backward-compatible aliases
RE_ROW1_STOP = RE_ROW_STOP
RE_ROW1_START = RE_ROW_START


def getRowFromMenuItem(text: str, isStop: bool = False) -> str:
    """
    Extracts the row number from a menu item text.
    Returns the string row number (e.g. '1', '2') or '1' if not explicitly found.
    """
    if not text:
        return "1"
    if isStop:
        m = RE_ROW_STOP.search(text)
        if m and m.group(3):
            return m.group(3)
    else:
        m = RE_ROW_START.search(text)
        if m and m.group(2):
            return m.group(2)
    return "1"


def getColumnFromMenuItem(text: str, isStop: bool = False) -> str:
    """Extracts the column letters from a menu item text, or an empty string if there are none."""
    m = (RE_COLUMN_STOP if isStop else RE_COLUMN_START).search(text or "")
    return (m.group(1) or "").upper() if m else ""


class RowAxis:
    """Google Sheets' setting that reads a header row whenever the column changes."""
    reStop = RE_ROW_STOP
    reStart = RE_ROW_START
    getTarget = staticmethod(getRowFromMenuItem)

    @staticmethod
    def startMessage(target: str) -> str:
        return _("Verbalize row {row} on column changes enabled.").format(row=target)

    @staticmethod
    def stopMessage(target: str) -> str:
        return _("Stop verbalizing row {row} on column changes.").format(row=target)


class ColumnAxis:
    """Google Sheets' setting that reads a header column whenever the row changes."""
    reStop = RE_COLUMN_STOP
    reStart = RE_COLUMN_START
    getTarget = staticmethod(getColumnFromMenuItem)

    @staticmethod
    def startMessage(target: str) -> str:
        return _("Verbalize column {column} on row changes enabled.").format(column=target)

    @staticmethod
    def stopMessage(target: str) -> str:
        if not target:
            return _("Stop verbalizing column on row changes.")
        return _("Stop verbalizing column {column} on row changes.").format(column=target)


def getMnemonic(text: str) -> Optional[str]:
    """
    Extracts the single-character keyboard accelerator mnemonic from menu item text.
    For example:
      'Verbalize row 4 on column changes w' -> 'w'
      'Stop verbalizing row 1 w' -> 'w'
      'Verbalize to screen reader s ►' -> 's'
    """
    if not text:
        return None
    clean = re.sub(r"[►>›»\s]+$", "", text).strip()
    m = re.search(r"(?:^|\s)([a-zA-Z0-9])$", clean)
    if m:
        return m.group(1).lower()
    return None

# Timing intervals (in milliseconds)
INITIAL_LOAD_DELAY = 1500  # Delay after sheet focus before automatic check
MENU_OPEN_WAIT = 180       # Wait for Accessibility menu to open
SUBMENU_OPEN_WAIT = 180    # Wait for Verbalize submenu to open
STEP_WAIT = 100            # Wait between fallback menu navigation key presses
MAX_NAV_STEPS = 20         # Maximum down-arrows to prevent infinite loops

DEBUG_LOG_FILE = r"D:\Sheets Add-on\debug_log.txt"


def parseCellCoord(text: str):
    """
    Extracts (column, row) from cell strings such as 'B5', 'C10: 2500', 'Row 2 Column B', etc.
    Returns (column_letter, row_number) or (None, None).
    """
    if not text:
        return None, None
    m = re.search(r"\b([A-Z]{1,3})(\d+)\b", text)
    if m:
        return m.group(1), int(m.group(2))
    return None, None


def debugLog(msg: str):
    """Writes timestamped diagnostic messages to debug_log.txt."""
    try:
        with open(DEBUG_LOG_FILE, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now().strftime('%H:%M:%S.%f')[:12]}] {msg}\n")
    except Exception:
        pass


def safeGet(obj, attr: str, default=None):
    """Safely retrieves an attribute from an object, returning default on COMError/AttributeError."""
    try:
        val = getattr(obj, attr, default)
        return val if val is not None else default
    except Exception:
        return default


def sendKey(keyName: str) -> bool:
    """Sends a keystroke using NVDA's KeyboardInputGesture."""
    try:
        gesture = keyboardHandler.KeyboardInputGesture.fromName(keyName)
        gesture.send()
        return True
    except Exception as e:
        logHandler.log.error(f"GoogleSheetsRowVerbalizer: Failed to send key '{keyName}': {e}")
        debugLog(f"sendKey ERROR for '{keyName}': {e}")
        return False


NON_BROWSER_APPS = frozenset({
    "antigravity",
    "code",
    "devenv",
    "notepad",
    "slack",
    "teams",
    "discord",
    "explorer"
})


def isChrome(obj) -> bool:
    """Checks whether the given NVDAObject belongs to a supported web browser."""
    if not obj:
        return False

    appModule = safeGet(obj, "appModule")
    appName = safeGet(appModule, "appName", "").lower()
    if appName in NON_BROWSER_APPS:
        return False
    if appName in BROWSER_APP_NAMES:
        return True

    fg = api.getForegroundObject()
    if fg:
        fgApp = safeGet(safeGet(fg, "appModule"), "appName", "").lower()
        if fgApp in NON_BROWSER_APPS:
            return False
        if fgApp in BROWSER_APP_NAMES:
            return True

    wClass = safeGet(obj, "windowClassName", "")
    if "Chrome_WidgetWin" in wClass or "Chrome_RenderWidgetHost" in wClass or "MozillaWindowClass" in wClass:
        if appName not in NON_BROWSER_APPS:
            return True

    return False


def isGoogleSheets(obj) -> bool:
    """Checks whether the active context is located within a Google Sheets document."""
    if not isChrome(obj):
        return False

    fg = api.getForegroundObject()
    if fg:
        fgName = (safeGet(fg, "name", "") or "").lower()
        if "google sheets" in fgName or "google spreadsheet" in fgName or "sheets.google.com" in fgName:
            return True

    wText = (safeGet(obj, "windowText", "") or "").lower()
    if "google sheets" in wText or "google spreadsheet" in wText:
        return True

    ancestors = []
    try:
        ancestors.extend(api.getFocusAncestors())
    except Exception:
        pass

    curr = obj
    while curr:
        ancestors.append(curr)
        curr = safeGet(curr, "parent")

    for node in ancestors:
        name = (safeGet(node, "name", "") or "").lower()
        val = (safeGet(node, "value", "") or "").lower()

        if "google sheets" in name or "google spreadsheet" in name:
            return True
        if "docs.google.com/spreadsheets" in val or "spreadsheets/d/" in val:
            return True

        ia2Attrs = safeGet(node, "IA2Attributes")
        if isinstance(ia2Attrs, dict):
            ia2Url = ia2Attrs.get("url", "").lower()
            if "docs.google.com/spreadsheets" in ia2Url or "spreadsheets/d/" in ia2Url:
                return True

    return False


def isGoogleSheetsWindow() -> bool:
    """
    Checks only the foreground window's title for Google Sheets.
    Quick enough to call while NVDA is looking up the script for a key press.
    """
    try:
        import winUser
        title = winUser.getWindowText(api.getForegroundObject().windowHandle) or ""
    except Exception:
        return False
    return "google sheets" in title.lower()


def getGoogleSheetsDocId(obj) -> Optional[str]:
    """Extracts a unique, stable document identifier for the active Google Sheet."""
    if not isGoogleSheets(obj):
        return None

    ancestors = []
    try:
        ancestors.extend(api.getFocusAncestors())
    except Exception:
        pass

    curr = obj
    while curr:
        ancestors.append(curr)
        curr = safeGet(curr, "parent")

    for node in ancestors:
        url = safeGet(node, "value", "") or ""
        if "spreadsheets/d/" in url:
            m = re.search(r"spreadsheets/d/([a-zA-Z0-9-_]+)", url)
            if m:
                return m.group(1)
            return url

        ia2Attrs = safeGet(node, "IA2Attributes")
        if isinstance(ia2Attrs, dict):
            ia2Url = ia2Attrs.get("url", "")
            if "spreadsheets/d/" in ia2Url:
                m = re.search(r"spreadsheets/d/([a-zA-Z0-9-_]+)", ia2Url)
                if m:
                    return m.group(1)
                return ia2Url

    for node in ancestors:
        docName = safeGet(node, "name", "") or ""
        if "google sheets" in docName.lower() or "google spreadsheet" in docName.lower():
            hwnd = safeGet(node, "windowHandle", 0)
            return f"{docName}_{hwnd}"

    fg = api.getForegroundObject()
    if fg:
        fgName = safeGet(fg, "name", "") or ""
        hwnd = safeGet(fg, "windowHandle", 0)
        return f"{fgName}_{hwnd}"

    return None


class VerbalizationChecker:
    """
    Asynchronous state machine that safely inspects and enables
    'Verbalize row 1 on column changes' in Google Sheets, or
    'Verbalize column A on row changes' when axis is ColumnAxis.
    """

    def __init__(self, plugin, isManual: bool = False, axis=RowAxis):
        self.plugin = plugin
        self.isManual = isManual
        self.axis = axis
        self.aborted = False
        self.stepTimer = None
        self.stage = 1
        self.retryCount = 0
        self.navCount = 0
        self.targetItem = None
        self.targetRowNum = "1"
        self.isStopTarget = False
        self.targetMsg = ""
        self.visitedItems: List[str] = []

    @property
    def isRunning(self) -> bool:
        return not self.aborted and self.stepTimer is not None

    def abort(self, message: Optional[str] = None, logWarn: Optional[str] = None, sendEscapes: int = 2):
        """Safely terminates the check sequence and dismisses open menus."""
        self.aborted = True
        if self.stepTimer:
            try:
                self.stepTimer.Stop()
            except Exception:
                pass
            self.stepTimer = None

        for _ in range(sendEscapes):
            sendKey("escape")

        debugLog(f"abort(): message='{message}', logWarn='{logWarn}', sendEscapes={sendEscapes}")

        if logWarn:
            logHandler.log.warning(f"GoogleSheetsRowVerbalizer: {logWarn}")

        if message:
            ui.message(message)

        if self.plugin._checker is self:
            self.plugin._checker = None

    def start(self):
        """Initiates the state machine verification."""
        focus = api.getFocusObject()
        sheetsActive = isGoogleSheets(focus)
        fRole = safeGet(focus, "role")
        fName = safeGet(focus, "name", "")
        fApp = safeGet(safeGet(focus, "appModule"), "appName")
        fg = api.getForegroundObject()
        fgName = safeGet(fg, "name", "")

        debugLog(
            f"start(): sheetsActive={sheetsActive}, role={fRole}, name='{fName}', "
            f"app='{fApp}', fgName='{fgName}'"
        )

        if not sheetsActive:
            debugLog("start(): Not identified as Google Sheets.")
            if self.isManual:
                ui.message(_("Not in a Google Sheets document."))
            return

        # Case 5: Check if an Accessibility menu or submenu is already open
        if self._handleAlreadyOpenMenu(focus):
            return

        # Strategy 1: Alt+A (Native Chrome/Brave Google Sheets shortcut for Accessibility menu)
        debugLog("start(): Trying Strategy 1: Alt+A")
        self.stage = 1
        self.retryCount = 0
        sendKey("alt+a")
        self.stepTimer = core.callLater(MENU_OPEN_WAIT, self._stepVerifyMenuOpen)

    def _handleAlreadyOpenMenu(self, focus) -> bool:
        """Handles Case 5: When the command is invoked while a menu is already open."""
        role = safeGet(focus, "role")
        if role not in (controlTypes.Role.MENUITEM, controlTypes.Role.POPUPMENU, controlTypes.Role.MENU):
            return False

        name = (safeGet(focus, "name", "") or "").lower()
        debugLog(f"_handleAlreadyOpenMenu: name='{name}', role={role}")

        # Already on "Stop verbalizing row..."
        if self.axis.reStop.search(name):
            rowNum = self.axis.getTarget(name, isStop=True)
            if not self.isManual:
                debugLog(f"Already on 'Stop verbalizing row {rowNum}'. Preserving setting (auto mode).")
                self.plugin.markDocumentVerified(focus)
                self.abort(sendEscapes=2)
                return True
            else:
                debugLog(f"Already on 'Stop verbalizing row {rowNum}'. Activating Stop with Enter (manual mode).")
                sendKey("enter")
                self.plugin.unmarkDocumentVerified(focus)
                msg = self.axis.stopMessage(rowNum)
                self.abort(message=msg, sendEscapes=0)
                return True

        # Already on "Verbalize row {N} on column changes"
        if self.axis.reStart.search(name):
            rowNum = self.axis.getTarget(name, isStop=False)
            debugLog(f"Already on 'Verbalize row {rowNum} on column changes'. Activating.")
            sendKey("enter")
            self.plugin.markDocumentVerified(focus)
            msg = self.axis.startMessage(rowNum)
            self.abort(message=msg, sendEscapes=0)
            return True

        # Already on "Verbalize to screen reader"
        if RE_VERBALIZE_SUBMENU.search(name):
            debugLog("Already on 'Verbalize to screen reader'. Opening submenu.")
            sendKey("rightArrow")
            self.stepTimer = core.callLater(SUBMENU_OPEN_WAIT, self._stepInspectSubmenu)
            return True

        return False

    def _stepVerifyMenuOpen(self):
        """Verifies whether the Accessibility menu or menubar item opened."""
        if self.aborted:
            return

        focus = api.getFocusObject()
        if not isChrome(focus):
            debugLog("Lost browser focus while waiting for Accessibility menu")
            self.abort(logWarn="Lost browser focus", sendEscapes=1)
            return

        fRole = safeGet(focus, "role")
        fName = safeGet(focus, "name", "") or ""
        parent = safeGet(focus, "parent")
        pRole = safeGet(parent, "role")
        pName = safeGet(parent, "name", "") or ""

        debugLog(
            f"_stepVerifyMenuOpen stage={self.stage}, retry={self.retryCount}: "
            f"focusRole={fRole}, focusName='{fName}', parentRole={pRole}, parentName='{pName}'"
        )

        # Check if focus is on "Accessibility" on the menubar
        if fName.lower() == "accessibility":
            debugLog("Focus is on 'Accessibility' menubar item. Sending Down Arrow to open the dropdown menu.")
            sendKey("downArrow")
            self.navCount = 0
            self.visitedItems = []
            self.stepTimer = core.callLater(MENU_OPEN_WAIT, self._stepFindVerbalizeInDropdown)
            return

        # Check if a popup menu is already open
        if pRole in (controlTypes.Role.POPUPMENU, controlTypes.Role.MENU) or fRole in (controlTypes.Role.POPUPMENU, controlTypes.Role.MENU):
            menuObj = focus if fRole in (controlTypes.Role.POPUPMENU, controlTypes.Role.MENU) else parent
            children = safeGet(menuObj, "children", []) or []
            childNames = [safeGet(c, "name", "") for c in children if c]
            debugLog(f"Menu container active! Items: {childNames}")

            # Check if this container is the menubar
            if "File" in childNames and "Edit" in childNames:
                debugLog("On menubar, sending Down Arrow to open dropdown.")
                sendKey("downArrow")
                self.navCount = 0
                self.visitedItems = []
                self.stepTimer = core.callLater(MENU_OPEN_WAIT, self._stepFindVerbalizeInDropdown)
                return

            # It is the dropdown menu
            self.navCount = 0
            self.visitedItems = []
            self._stepFindVerbalizeInDropdown()
            return

        # If not open yet on this stage, retry once
        self.retryCount += 1
        if self.retryCount <= 1:
            self.stepTimer = core.callLater(150, self._stepVerifyMenuOpen)
            return

        # Fallback to next strategy
        self.retryCount = 0
        if self.stage == 1:
            # Strategy 2: Try Alt+Shift+A (Compatible shortcuts mode)
            self.stage = 2
            debugLog("Strategy 1 (Alt+A) timed out. Trying Strategy 2: Alt+Shift+A")
            sendKey("alt+shift+a")
            self.stepTimer = core.callLater(MENU_OPEN_WAIT, self._stepVerifyMenuOpen)
            return

        elif self.stage == 2:
            # Strategy 3: Menubar navigation: Alt+F (File) -> Left Arrow (wraps to Accessibility) -> Down Arrow
            self.stage = 3
            debugLog("Strategy 2 (Alt+Shift+A) timed out. Trying Strategy 3: Alt+F -> Left -> Down")
            sendKey("alt+f")
            self.stepTimer = core.callLater(200, self._stepMenubarNavigate)
            return

        else:
            debugLog("All menu opening strategies failed.")
            self.abort(
                message=_("Google Sheets verbalization state could not be determined.") if self.isManual else None,
                logWarn="Accessibility menu could not be opened. Ensure Screen reader support is enabled in Google Sheets (Ctrl+Alt+Z).",
                sendEscapes=1
            )

    def _stepMenubarNavigate(self):
        """Executes Left Arrow then Down Arrow to open Accessibility menu from File menu."""
        if self.aborted:
            return
        debugLog("_stepMenubarNavigate: sending Left Arrow (wraps to Accessibility) then Down Arrow")
        sendKey("leftArrow")
        core.callLater(100, lambda: sendKey("downArrow"))
        self.stepTimer = core.callLater(MENU_OPEN_WAIT + 100, self._stepFindVerbalizeInDropdown)

    def _stepFindVerbalizeInDropdown(self):
        """Locates and opens the 'Verbalize to screen reader' submenu inside the Accessibility menu."""
        if self.aborted:
            return

        focus = api.getFocusObject()
        fName = safeGet(focus, "name", "") or ""
        fRole = safeGet(focus, "role")
        parent = safeGet(focus, "parent")
        pRole = safeGet(parent, "role")
        self.visitedItems.append(fName)

        debugLog(f"_stepFindVerbalizeInDropdown: navCount={self.navCount}, focus='{fName}', role={fRole}, parentRole={pRole}")

        # Check if focused item is "Verbalize to screen reader"
        if RE_VERBALIZE_SUBMENU.search(fName):
            debugLog(f"Found verbalize submenu item: '{fName}'. Sending Right Arrow to open submenu.")
            sendKey("rightArrow")
            self.retryCount = 0
            self.stepTimer = core.callLater(SUBMENU_OPEN_WAIT, self._stepInspectSubmenu)
            return

        # Check children of current menu container
        menuObj = focus if fRole in (controlTypes.Role.POPUPMENU, controlTypes.Role.MENU) else parent
        children = safeGet(menuObj, "children", []) or []
        if children:
            childNames = [safeGet(c, "name", "") for c in children if c]
            debugLog(f"Dropdown items: {childNames}")

            # If still on the menubar, send Down Arrow
            if "File" in childNames and "Edit" in childNames:
                debugLog("Still on menubar, pressing Down Arrow to open dropdown.")
                sendKey("downArrow")
                self.stepTimer = core.callLater(MENU_OPEN_WAIT, self._stepFindVerbalizeInDropdown)
                return

            hasVerbalize = any(RE_VERBALIZE_SUBMENU.search(c) for c in childNames)
            if not hasVerbalize and len(childNames) > 3:
                debugLog(f"Accessibility dropdown does not contain 'Verbalize': {childNames}")
                self.abort(
                    message=_("Google Sheets verbalization state could not be determined."),
                    logWarn=f"Accessibility menu items do not contain 'Verbalize'. Items: {childNames}",
                    sendEscapes=2
                )
                return

        # Step down to next item in the dropdown
        self.navCount += 1
        if self.navCount > MAX_NAV_STEPS:
            debugLog(f"Exceeded MAX_NAV_STEPS in dropdown. Visited: {self.visitedItems}")
            self.abort(
                message=_("Google Sheets verbalization state could not be determined."),
                logWarn=f"Exceeded MAX_NAV_STEPS searching for 'Verbalize'. Visited: {self.visitedItems}",
                sendEscapes=2
            )
            return

        sendKey("downArrow")
        self.stepTimer = core.callLater(STEP_WAIT, self._stepFindVerbalizeInDropdown)

    def _stepInspectSubmenu(self):
        """Inspects the 'Verbalize to screen reader' submenu to determine current state."""
        if self.aborted:
            return

        focus = api.getFocusObject()
        if not isChrome(focus):
            debugLog("Lost browser focus while inspecting submenu")
            self.abort(logWarn="Lost browser focus while inspecting submenu", sendEscapes=2)
            return

        fName = safeGet(focus, "name", "") or ""
        fRole = safeGet(focus, "role")
        parent = safeGet(focus, "parent")
        pRole = safeGet(parent, "role")
        debugLog(f"_stepInspectSubmenu: focusName='{fName}', role={fRole}, parentRole={pRole}")

        menuObj = focus if fRole in (controlTypes.Role.POPUPMENU, controlTypes.Role.MENU) else parent
        children = safeGet(menuObj, "children", []) or []

        # 1. Direct inspection of submenu children if available
        if children:
            childNames = [safeGet(c, "name", "") for c in children if c]
            debugLog(f"Submenu children: {childNames}")
            for child in children:
                if not child:
                    continue
                cName = safeGet(child, "name", "") or ""

                # Case 2 / Case 6: "Stop verbalizing row {N}"
                if self.axis.reStop.search(cName):
                    rowNum = self.axis.getTarget(cName, isStop=True)
                    if not self.isManual:
                        debugLog(f"MATCH: Detected already enabled state for row {rowNum} via item '{cName}' in submenu children (auto mode). Preserving.")
                        self.plugin.markDocumentVerified(focus)
                        self.abort(sendEscapes=2)
                        return
                    else:
                        debugLog(f"MATCH: Detected enabled state for row {rowNum} via item '{cName}' in submenu children (manual mode). Direct activation.")
                        msg = self.axis.stopMessage(rowNum)
                        self._activateSubmenuItemDirect(cName, rowNum, isStop=True, msg=msg)
                        return

                # Case 1: DISABLED ("Verbalize row {N} on column changes")
                if self.axis.reStart.search(cName) and not self.axis.reStop.search(cName):
                    rowNum = self.axis.getTarget(cName, isStop=False)
                    debugLog(f"MATCH: Detected disabled state for row {rowNum} via item '{cName}' in submenu children! Direct activation.")
                    msg = self.axis.startMessage(rowNum)
                    self._activateSubmenuItemDirect(cName, rowNum, isStop=False, msg=msg)
                    return

        # 2. Sequential keyboard verification through submenu items
        self.navCount = 0
        self.visitedItems = []
        self._stepNavigateSubmenuItems()

    def _activateSubmenuItemDirect(self, targetName: str, rowNum: str, isStop: bool, msg: str):
        """
        Directly activates the target submenu item using its keyboard accelerator (e.g. 'w'),
        instantly jumping to and triggering it without stepping through intermediate options.
        """
        focus = api.getFocusObject()
        currentName = safeGet(focus, "name", "") or ""

        # If already focused on target item, activate immediately with Enter
        if currentName == targetName or (isStop and self.axis.reStop.search(currentName)) or (not isStop and self.axis.reStart.search(currentName)):
            debugLog(f"Already focused on target '{currentName}'. Sending Enter!")
            sendKey("enter")
            if isStop:
                self.plugin.unmarkDocumentVerified(focus)
            else:
                self.plugin.markDocumentVerified(focus)
            self.abort(message=msg, sendEscapes=0)
            return

        # Check for keyboard mnemonic (e.g. 'w' from 'Verbalize row 4 on column changes w')
        # Look only after the matched label, so that a row number or column letter isn't taken for it.
        labelMatch = (self.axis.reStop if isStop else self.axis.reStart).search(targetName)
        mnemonic = getMnemonic(targetName[labelMatch.end():] if labelMatch else targetName)
        if mnemonic:
            debugLog(f"Direct jump: Sending mnemonic key '{mnemonic}' for target '{targetName}'")
            sendKey(mnemonic)
            self.targetItem = targetName
            self.targetRowNum = rowNum
            self.isStopTarget = isStop
            self.targetMsg = msg
            self.stepTimer = core.callLater(70, self._stepVerifyDirectActivation)
            return

        # Fallback to navigating down to target if no mnemonic found
        debugLog(f"No mnemonic for '{targetName}', falling back to navigation.")
        self.targetItem = targetName
        self.targetRowNum = rowNum
        self.isStopTarget = isStop
        self.targetMsg = msg
        self.navCount = 0
        self._stepNavigateSubmenuToTarget()

    def _stepVerifyDirectActivation(self):
        """Verifies whether the direct mnemonic key press activated or focused the target item."""
        if self.aborted:
            return

        focus = api.getFocusObject()
        fRole = safeGet(focus, "role")
        fName = safeGet(focus, "name", "") or ""
        debugLog(f"_stepVerifyDirectActivation: focusRole={fRole}, focusName='{fName}'")

        # 1. Menu closed! Mnemonic directly executed the command in Google Sheets
        if fRole not in (controlTypes.Role.MENUITEM, controlTypes.Role.POPUPMENU, controlTypes.Role.MENU):
            debugLog("Direct mnemonic immediately executed command (menu dismissed)!")
            if self.isStopTarget:
                self.plugin.unmarkDocumentVerified(focus)
            else:
                self.plugin.markDocumentVerified(focus)
            self.abort(message=self.targetMsg, sendEscapes=0)
            return

        # 2. Focus jumped directly to target item! Send Enter to activate it
        if fName == self.targetItem or (self.isStopTarget and self.axis.reStop.search(fName)) or (not self.isStopTarget and self.axis.reStart.search(fName)):
            debugLog(f"Mnemonic focused target '{fName}'. Sending Enter to activate!")
            sendKey("enter")
            if self.isStopTarget:
                self.plugin.unmarkDocumentVerified(focus)
            else:
                self.plugin.markDocumentVerified(focus)
            self.abort(message=self.targetMsg, sendEscapes=0)
            return

        # 3. If still on another menu item, fall back to navigation
        debugLog(f"Direct mnemonic did not reach target (current: '{fName}'). Falling back to navigation.")
        self.navCount = 0
        self._stepNavigateSubmenuToTarget()

    def _stepNavigateSubmenuToTarget(self):
        """Navigates down through submenu until the target item is focused, then activates."""
        if self.aborted:
            return
        focus = api.getFocusObject()
        fName = safeGet(focus, "name", "") or ""
        debugLog(f"_stepNavigateSubmenuToTarget: target='{self.targetItem}', current='{fName}'")

        if fName == self.targetItem or (self.isStopTarget and self.axis.reStop.search(fName)) or (not self.isStopTarget and self.axis.reStart.search(fName)):
            rowNum = self.targetRowNum or self.axis.getTarget(fName, isStop=self.isStopTarget)
            debugLog(f"Reached target '{fName}'. Sending Enter!")
            sendKey("enter")
            if self.isStopTarget:
                self.plugin.unmarkDocumentVerified(focus)
                msg = self.axis.stopMessage(rowNum)
            else:
                self.plugin.markDocumentVerified(focus)
                msg = self.axis.startMessage(rowNum)
            self.abort(message=msg, sendEscapes=0)
            return

        self.navCount += 1
        if self.navCount > MAX_NAV_STEPS:
            debugLog("Failed to navigate to target item in submenu.")
            self.abort(
                message=_("Google Sheets verbalization state could not be determined."),
                sendEscapes=2
            )
            return

        sendKey("downArrow")
        self.stepTimer = core.callLater(STEP_WAIT, self._stepNavigateSubmenuToTarget)

    def _stepNavigateSubmenuItems(self):
        """Navigates through the submenu items verifying accessible names at each step."""
        if self.aborted:
            return

        focus = api.getFocusObject()
        fName = safeGet(focus, "name", "") or ""
        self.visitedItems.append(fName)
        debugLog(f"_stepNavigateSubmenuItems: navCount={self.navCount}, focus='{fName}'")

        # Case 2 / Case 6: "Stop verbalizing row {N}"
        if self.axis.reStop.search(fName):
            rowNum = self.axis.getTarget(fName, isStop=True)
            if not self.isManual:
                debugLog(f"MATCH: Focused item '{fName}' matches RE_ROW_STOP for row {rowNum} (auto mode). Preserving.")
                self.plugin.markDocumentVerified(focus)
                self.abort(sendEscapes=2)
                return
            else:
                debugLog(f"MATCH: Focused item '{fName}' matches RE_ROW_STOP for row {rowNum} (manual mode). Activating Stop with Enter.")
                sendKey("enter")
                self.plugin.unmarkDocumentVerified(focus)
                msg = self.axis.stopMessage(rowNum)
                self.abort(message=msg, sendEscapes=0)
                return

        # Case 1: DISABLED ("Verbalize row {N} on column changes")
        if self.axis.reStart.search(fName) and not self.axis.reStop.search(fName):
            rowNum = self.axis.getTarget(fName, isStop=False)
            debugLog(f"MATCH: Focused item '{fName}' matches RE_ROW_START for row {rowNum}! Activating with Enter.")
            sendKey("enter")
            self.plugin.markDocumentVerified(focus)
            msg = self.axis.startMessage(rowNum)
            self.abort(message=msg, sendEscapes=0)
            return

        # Move to next item
        self.navCount += 1
        if self.navCount > MAX_NAV_STEPS:
            debugLog(f"Exceeded MAX_NAV_STEPS in submenu. Visited: {self.visitedItems}")
            self.abort(
                message=_("Google Sheets verbalization state could not be determined."),
                logWarn=f"Submenu items did not contain expected verbalization setting. Visited: {self.visitedItems}",
                sendEscapes=2
            )
            return

        sendKey("downArrow")
        self.stepTimer = core.callLater(STEP_WAIT, self._stepNavigateSubmenuItems)
