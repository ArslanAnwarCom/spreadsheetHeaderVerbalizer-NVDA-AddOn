# -*- coding: UTF-8 -*-
# NVDA Add-on: Spreadsheet Header Verbalizer
# Author: Arslan Anwar
# License: GNU General Public License v2 (or later)

from typing import Optional

try:
    import addonHandler
    import api
    import config
    import globalPluginHandler
    import globalVars
    import inputCore
    from gui import guiHelper, settingsDialogs
    try:
        from gui import NVDASettingsDialog
        from gui.settingsDialogs import SettingsPanel
    except Exception:
        NVDASettingsDialog = None
        SettingsPanel = object
    import logHandler
    import scriptHandler
    import ui
    import wx
    addonHandler.initTranslation()
except ImportError:
    addonHandler = None
    api = None
    config = None
    globalPluginHandler = type("globalPluginHandler", (), {"GlobalPlugin": object})
    globalVars = None
    inputCore = None
    guiHelper = None
    settingsDialogs = None
    NVDASettingsDialog = None
    SettingsPanel = object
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
    scriptHandler = type("scriptHandler", (), {"script": lambda **kw: lambda f: f})
    ui = type("ui", (), {"message": lambda *a: None})
    wx = None
    _ = lambda s: s

from .excel_verbalizer import ExcelRowVerbalizer, isExcel
from .updater import (
    CONFIG_SECTION,
    checkForUpdates,
    ensureConfigSpec,
    isLegacySelfAddon,
)
from .verbalizer import (
    ColumnAxis,
    RowAxis,
    VerbalizationChecker,
    getGoogleSheetsDocId,
    isChrome,
    isGoogleSheets,
    isGoogleSheetsWindow,
    debugLog,
)

ensureConfigSpec()


class SpreadsheetHeaderVerbalizerPanel(SettingsPanel):
    """Settings panel in NVDA Settings -> Spreadsheet Header Verbalizer."""

    title = _("Spreadsheet Header Verbalizer")

    def makeSettings(self, settingsSizer):
        ensureConfigSpec()
        sHelper = guiHelper.BoxSizerHelper(self, sizer=settingsSizer)

        self.autoCheckUpdates = sHelper.addItem(
            wx.CheckBox(self, label=_("Automatically check for updates when NVDA starts"))
        )
        self.autoCheckUpdates.SetValue(bool(config.conf[CONFIG_SECTION]["autoCheckUpdates"]))

        self.checkNowBtn = sHelper.addItem(
            wx.Button(self, label=_("Check for updates &now"))
        )
        self.checkNowBtn.Bind(wx.EVT_BUTTON, self.onCheckNow)

    def onCheckNow(self, evt):
        checkForUpdates(manual=True)

    def onSave(self):
        ensureConfigSpec()
        config.conf[CONFIG_SECTION]["autoCheckUpdates"] = self.autoCheckUpdates.GetValue()


class GlobalPlugin(globalPluginHandler.GlobalPlugin):
    """
    NVDA Global Plugin that toggles verbalizing the currently focused row
    on column changes (NVDA+Shift+R) or the current column on row changes (NVDA+Shift+C)
    in Google Sheets and Microsoft Excel purely on-demand,
    and includes an NVDA Settings panel + GitHub Releases auto-updater.
    """

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        ensureConfigSpec()
        self._checker: Optional[VerbalizationChecker] = None
        self._excelVerbalizer = ExcelRowVerbalizer()
        self._startupTimer = None

        if addonHandler is not None:
            try:
                for addon in addonHandler.getAvailableAddons():
                    if not addon.isPendingRemove and isLegacySelfAddon(addon):
                        addon.requestRemove()
            except Exception:
                pass

        if NVDASettingsDialog is not None and hasattr(settingsDialogs, "SettingsPanel"):
            if not any(
                cls.__name__ == "SpreadsheetHeaderVerbalizerPanel"
                for cls in NVDASettingsDialog.categoryClasses
            ):
                NVDASettingsDialog.categoryClasses.append(SpreadsheetHeaderVerbalizerPanel)

        if inputCore is not None:
            inputCore.decide_executeGesture.register(self._resolveShortcutConflict)

        if (
            wx is not None
            and globalVars is not None
            and config is not None
            and not globalVars.appArgs.secure
            and config.conf[CONFIG_SECTION]["autoCheckUpdates"]
        ):
            self._startupTimer = wx.CallLater(8000, self._runStartupUpdateCheck)

        logHandler.log.info("SpreadsheetHeaderVerbalizer: Global plugin initialized (Google Sheets + Excel).")

    def _runStartupUpdateCheck(self):
        self._startupTimer = None
        checkForUpdates(manual=False)

    def markDocumentVerified(self, obj):
        """No-op kept for backwards compatibility."""
        pass

    def unmarkDocumentVerified(self, obj):
        """No-op kept for backwards compatibility."""
        pass

    def event_gainFocus(self, obj, nextHandler):
        """Announces configured Excel header cells before the focused cell when moving across columns or rows."""
        if isExcel(obj):
            try:
                self._excelVerbalizer.handleGainFocus(obj)
            except Exception as e:
                debugLog(f"Excel event_gainFocus error: {e}")
        nextHandler()

    def getScript(self, gesture):
        """
        Only intercept NVDA+Shift+R inside supported browsers or Microsoft Excel, and
        NVDA+Shift+C inside Google Sheets or Microsoft Excel;
        pass the gestures through untouched in all other applications.
        """
        script = super().getScript(gesture)
        if api is None:
            return script
        try:
            if script == self.script_enableRowVerbalization:
                focus = api.getFocusObject()
                if not isChrome(focus) and not isExcel(focus):
                    return None
            elif script == self.script_enableColumnVerbalization:
                focus = api.getFocusObject()
                if not isExcel(focus) and not (isChrome(focus) and isGoogleSheetsWindow()):
                    return None
        except Exception:
            pass
        return script

    def _resolveShortcutConflict(self, gesture=None, **kwargs):
        """
        Makes this add-on's header shortcuts win over another add-on's inside spreadsheets.
        NVDA asks add-ons for a script in no fixed order, so when another one (such as Typing SFX)
        also uses NVDA+Shift+C, either could run. Shortcuts that the user has changed in the
        Input Gestures dialog are left alone. Always returns True, so the key press carries on.
        """
        try:
            ownScript = self.getScript(gesture)
            if ownScript is None or ownScript not in (
                self.script_enableRowVerbalization,
                self.script_enableColumnVerbalization,
            ):
                return True
            if scriptHandler.getGlobalMapScripts(gesture):
                return True
            otherOwner = getattr(gesture.script, "__self__", None)
            if otherOwner is not self and isinstance(otherOwner, globalPluginHandler.GlobalPlugin):
                gesture.script = ownScript
        except Exception as e:
            debugLog(f"Shortcut conflict check failed: {e}")
        return True

    def runVerbalizer(self, isManual: bool = True, axis=RowAxis):
        """Starts the verbalization checker state machine for a header row or header column."""
        if self._checker and self._checker.isRunning:
            ui.message(_("Google Sheets verbalization check is already in progress."))
            return

        self._checker = VerbalizationChecker(self, isManual=isManual, axis=axis)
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
        description=_(
            "Toggles verbalizing the currently focused column on row changes in Google Sheets and Microsoft Excel."
        ),
        category=_("Google Sheets and Excel"),
        gesture="kb:NVDA+shift+c",
    )
    def script_enableColumnVerbalization(self, gesture):
        """Manual shortcut: NVDA+Shift+C."""
        focus = api.getFocusObject()
        if isExcel(focus):
            self._excelVerbalizer.toggleColumnVerbalization(focus)
            return

        if isGoogleSheets(focus):
            self.runVerbalizer(isManual=True, axis=ColumnAxis)
            return

        ui.message(_("Not in a Google Sheets or Excel document."))

    @scriptHandler.script(
        description=_("Checks for Spreadsheet Header Verbalizer add-on updates."),
        category=_("Google Sheets and Excel"),
    )
    def script_checkForUpdates(self, gesture):
        """Manual update check command (assignable in Input Gestures)."""
        checkForUpdates(manual=True)

    def terminate(self):
        """Cleans up active state machine, updater timer, and Settings panel."""
        if inputCore is not None:
            inputCore.decide_executeGesture.unregister(self._resolveShortcutConflict)

        if self._startupTimer is not None:
            try:
                self._startupTimer.Stop()
            except Exception:
                pass
            self._startupTimer = None

        if NVDASettingsDialog is not None and hasattr(settingsDialogs, "SettingsPanel"):
            try:
                NVDASettingsDialog.categoryClasses.remove(SpreadsheetHeaderVerbalizerPanel)
            except ValueError:
                pass

        if self._checker:
            try:
                self._checker.abort(sendEscapes=0)
            except Exception:
                pass
            self._checker = None

        logHandler.log.info("SpreadsheetHeaderVerbalizer: Global plugin terminated.")
        super().terminate()
