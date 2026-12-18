# -*- coding: UTF-8 -*-
# NVDA Add-on: Google Sheets Row Verbalizer
# Author: Arslan Anwar
# License: GNU General Public License v2 (or later)

from typing import Optional

try:
    import addonHandler
    import api
    import globalPluginHandler
    import gui
    import logHandler
    import scriptHandler
    import ui
    import wx
    addonHandler.initTranslation()
except ImportError:
    addonHandler = None
    api = None
    globalPluginHandler = type("globalPluginHandler", (), {"GlobalPlugin": object})
    gui = None
    logHandler = type("logHandler", (), {"log": type("log", (), {"info": lambda *a: None, "debug": lambda *a: None, "warning": lambda *a: None, "error": lambda *a: None})})
    scriptHandler = type("scriptHandler", (), {"script": lambda **kw: lambda f: f})
    ui = type("ui", (), {"message": lambda *a: None})
    wx = None
    _ = lambda s: s

from .excel_verbalizer import ExcelRowVerbalizer, isExcel
from .updater import GitHubAutoUpdater
from .verbalizer import (
    VerbalizationChecker,
    getGoogleSheetsDocId,
    isChrome,
    isGoogleSheets,
    debugLog,
)


class GlobalPlugin(globalPluginHandler.GlobalPlugin):
    """
    NVDA Global Plugin that toggles verbalizing the currently focused row
    on column changes in Google Sheets and Microsoft Excel purely on-demand via NVDA+Shift+R.
    """

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._checker: Optional[VerbalizationChecker] = None
        self._excelVerbalizer = ExcelRowVerbalizer()
        self._updater = GitHubAutoUpdater()
        self._updateMenuItem = None
        self._initToolsMenu()
        self._updater.scheduleStartupCheck()
        logHandler.log.info("SpreadsheetHeaderVerbalizer: Global plugin initialized (Google Sheets + Excel).")

    def _initToolsMenu(self):
        if gui is None or wx is None:
            return
        try:
            toolsMenu = gui.mainFrame.sysTrayIcon.toolsMenu
            self._updateMenuItem = toolsMenu.Append(
                wx.ID_ANY,
                _("Check for Spreadsheet Header Verbalizer updates..."),
            )
            gui.mainFrame.sysTrayIcon.Bind(
                wx.EVT_MENU,
                self._onMenuCheckUpdates,
                self._updateMenuItem,
            )
        except Exception as e:
            debugLog(f"Failed to register Tools menu item: {e}")

    def _onMenuCheckUpdates(self, evt):
        self._updater.checkForUpdates(manual=True)

    def markDocumentVerified(self, obj):
        """No-op kept for backwards compatibility."""
        pass

    def unmarkDocumentVerified(self, obj):
        """No-op kept for backwards compatibility."""
        pass

    def event_gainFocus(self, obj, nextHandler):
        """Announces configured Excel header row cells before the focused cell when moving across columns."""
        if isExcel(obj):
            try:
                self._excelVerbalizer.handleGainFocus(obj)
            except Exception as e:
                debugLog(f"Excel event_gainFocus error: {e}")
        nextHandler()

    def getScript(self, gesture):
        """
        Only intercept NVDA+Shift+R inside supported browsers or Microsoft Excel;
        pass the gesture through untouched in all other applications.
        """
        script = super().getScript(gesture)
        if script == self.script_enableRowVerbalization and api is not None:
            try:
                focus = api.getFocusObject()
                if not isChrome(focus) and not isExcel(focus):
                    return None
            except Exception:
                pass
        return script

    def runVerbalizer(self, isManual: bool = True):
        """Starts the verbalization checker state machine."""
        if self._checker and self._checker.isRunning:
            ui.message(_("Google Sheets verbalization check is already in progress."))
            return

        self._checker = VerbalizationChecker(self, isManual=isManual)
        self._checker.start()

    @scriptHandler.script(
        description=_(
            "Toggles verbalizing the currently focused row on column changes in Google Sheets and Microsoft Excel."
        ),
        category=_("Google Sheets and Excel"),
        gesture="kb:NVDA+shift+r",
    )
    def script_enableRowVerbalization(self, gesture):
        """Manual shortcut: NVDA+Shift+R."""
        focus = api.getFocusObject()
        if isExcel(focus):
            self._excelVerbalizer.toggleRowVerbalization(focus)
            return

        if isGoogleSheets(focus):
            self.runVerbalizer(isManual=True)
            return

        ui.message(_("Not in a Google Sheets or Excel document."))

    @scriptHandler.script(
        description=_("Checks GitHub for Spreadsheet Header Verbalizer updates."),
        category=_("Google Sheets and Excel"),
    )
    def script_checkForUpdates(self, gesture):
        """Manual update check command (assignable in Input Gestures)."""
        self._updater.checkForUpdates(manual=True)

    def terminate(self):
        """Cleans up active state machine, updater, and Tools menu item."""
        if self._updater:
            self._updater.cancelStartupCheck()

        if self._updateMenuItem is not None and gui is not None:
            try:
                gui.mainFrame.sysTrayIcon.toolsMenu.Remove(self._updateMenuItem)
            except Exception:
                pass
            self._updateMenuItem = None

        if self._checker:
            try:
                self._checker.abort(sendEscapes=0)
            except Exception:
                pass
            self._checker = None

        logHandler.log.info("SpreadsheetRowVerbalizer: Global plugin terminated.")
        super().terminate()
