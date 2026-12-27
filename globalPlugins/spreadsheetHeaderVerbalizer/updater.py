# -*- coding: UTF-8 -*-
# NVDA Add-on: Spreadsheet Header Verbalizer
# Author: Arslan Anwar
# License: GNU General Public License v2 (or later)

"""
GitHub Releases auto-updater for Spreadsheet Header Verbalizer NVDA Add-on.
Modeled on the VLC-Media-Player-NVDA-AddOn updater architecture:
- Uses NVDA's config.conf spec for autoCheckUpdates, lastUpdateCheck, skippedVersion
- Presents an accessible UpdateAvailableDialog with release notes and Skip/Later/Update actions
- Downloads .nvda-addon assets with a cancellable wx.ProgressDialog
- Installs via addonHandler.AddonBundle / installAddonBundle and prompts to restart NVDA
"""

import json
import os
import re
import ssl
import tempfile
import threading
import time
import urllib.error
import urllib.request
import webbrowser

try:
    import addonHandler
    import config
    import core
    import globalVars
    import gui
    from logHandler import log
    import wx
    addonHandler.initTranslation()
except ImportError:
    addonHandler = None
    config = None
    core = None
    globalVars = None
    gui = None
    log = type(
        "log",
        (),
        {
            "info": lambda *a, **kw: None,
            "debug": lambda *a, **kw: None,
            "warning": lambda *a, **kw: None,
            "error": lambda *a, **kw: None,
        },
    )
    wx = type("wx", (), {"Dialog": object})
    _ = lambda s: s

GITHUB_REPO = "ArslanAnwarCom/spreadsheetHeaderVerbalizer-NVDA-AddOn"
GITHUB_LATEST_RELEASE_API = "https://api.github.com/repos/%s/releases/latest" % GITHUB_REPO
GITHUB_RELEASES_URL = "https://github.com/%s/releases" % GITHUB_REPO
CONFIG_SECTION = "spreadsheetHeaderVerbalizer"

CONFSPEC = {
    "autoCheckUpdates": "boolean(default=true)",
    "lastUpdateCheck": "integer(default=0)",
    "skippedVersion": "string(default='')",
}

_checkLock = threading.Lock()
_checkInProgress = False
_updateDialogOpen = False


def ensureConfigSpec():
    """Ensures all Spreadsheet Header Verbalizer config keys exist in config.conf.spec."""
    if config is None:
        return
    existing = config.conf.spec.get(CONFIG_SECTION)
    if existing is None:
        config.conf.spec[CONFIG_SECTION] = dict(CONFSPEC)
    else:
        for key, spec in CONFSPEC.items():
            if key not in existing:
                existing[key] = spec


def getAddon():
    """Returns the Addon instance for this add-on, or None."""
    if addonHandler is None:
        return None
    try:
        return addonHandler.getCodeAddon()
    except Exception:
        return None


def getCurrentVersion():
    """Returns the currently installed add-on version string."""
    addon = getAddon()
    if addon and addon.manifest.get("version"):
        return str(addon.manifest["version"]).strip()
    try:
        rootDir = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
        manifestPath = os.path.join(rootDir, "manifest.ini")
        if os.path.isfile(manifestPath):
            with open(manifestPath, "r", encoding="utf-8") as f:
                for line in f:
                    m = re.match(r"^\s*version\s*=\s*(.+?)\s*$", line)
                    if m:
                        return m.group(1).strip().strip('"').strip("'")
    except Exception:
        pass
    return "0.0.0"


def getAddonName():
    """Returns the add-on's manifest name (e.g. 'spreadsheetHeaderVerbalizer')."""
    addon = getAddon()
    if addon and addon.manifest.get("name"):
        return str(addon.manifest["name"]).strip()
    return "spreadsheetHeaderVerbalizer"


def isLegacySelfAddon(addon):
    """Returns True if addon is an older build of this add-on under a previous ID."""
    if not addon:
        return False
    return addon.name.lower() in {"googlesheetsrowverbalizer", "spreadsheetrowverbalizer"}


def normalizeVersionString(versionStr):
    """Strips leading 'v'/'V' and whitespace from a version/tag string."""
    s = (versionStr or "").strip()
    if s.lower().startswith("v") and len(s) > 1 and s[1].isdigit():
        s = s[1:]
    return s


def parseVersion(versionStr):
    """Parses a version string like 'v1.0.1' or '1.0.10' into a tuple of ints."""
    clean = normalizeVersionString(versionStr)
    nums = re.findall(r"\d+", clean)
    if not nums:
        return (0,)
    return tuple(int(n) for n in nums)


def isNewerVersion(latestStr, currentStr):
    """Returns True if latestStr represents a strictly newer version than currentStr."""
    latest = list(parseVersion(latestStr))
    current = list(parseVersion(currentStr))
    maxLen = max(len(latest), len(current))
    latest.extend([0] * (maxLen - len(latest)))
    current.extend([0] * (maxLen - len(current)))
    return tuple(latest) > tuple(current)


def _buildSslContext():
    """Creates a default SSL context for HTTPS requests."""
    try:
        return ssl.create_default_context()
    except Exception:
        return None


def parseReleasePayload(data):
    """Parses a GitHub Releases API JSON dict into release metadata, or None."""
    if not isinstance(data, dict):
        return None
    if data.get("draft") or data.get("prerelease"):
        return None

    tagName = (data.get("tag_name") or "").strip()
    version = normalizeVersionString(tagName)
    if not version:
        return None

    downloadUrl = ""
    assetName = ""
    assetSize = 0
    for asset in data.get("assets") or []:
        if not isinstance(asset, dict):
            continue
        name = (asset.get("name") or "").strip()
        url = (asset.get("browser_download_url") or "").strip()
        if name.lower().endswith(".nvda-addon") and url:
            downloadUrl = url
            assetName = name
            assetSize = int(asset.get("size") or 0)
            break

    return {
        "tagName": tagName,
        "version": version,
        "title": (data.get("name") or tagName).strip(),
        "notes": (data.get("body") or "").strip(),
        "htmlUrl": (data.get("html_url") or GITHUB_RELEASES_URL).strip(),
        "downloadUrl": downloadUrl,
        "assetName": assetName,
        "assetSize": assetSize,
    }


def fetchLatestRelease(currentVersion):
    """Queries GitHub Releases API and returns parsed release metadata dict, or None if no release exists."""
    req = urllib.request.Request(
        GITHUB_LATEST_RELEASE_API,
        headers={
            "User-Agent": "SpreadsheetHeaderVerbalizer-NVDA-AddOn/%s" % currentVersion,
            "Accept": "application/vnd.github+json",
        },
    )
    ctx = _buildSslContext()
    try:
        with urllib.request.urlopen(req, timeout=15, context=ctx) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return None
        raise

    data = json.loads(raw)
    return parseReleasePayload(data)


class UpdateAvailableDialog(wx.Dialog):
    """Accessible dialog notifying the user of a newer Spreadsheet Header Verbalizer release."""

    def __init__(self, parent, currentVersion, releaseInfo):
        super(UpdateAvailableDialog, self).__init__(
            parent,
            title=_("Spreadsheet Header Verbalizer Add-on Update Available"),
            style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER,
        )
        self.currentVersion = currentVersion
        self.releaseInfo = releaseInfo

        mainSizer = wx.BoxSizer(wx.VERTICAL)

        introText = _(
            "A new version of the Spreadsheet Header Verbalizer add-on is available.\n\n"
            "Installed version: {current}\n"
            "Latest version: {latest}"
        ).format(current=currentVersion, latest=releaseInfo["version"])
        introLabel = wx.StaticText(self, label=introText)
        introLabel.Wrap(460)
        mainSizer.Add(introLabel, flag=wx.ALL | wx.EXPAND, border=12)

        notes = releaseInfo.get("notes") or _("No release notes provided.")
        notesLabel = wx.StaticText(self, label=_("What's new:"))
        mainSizer.Add(notesLabel, flag=wx.LEFT | wx.RIGHT | wx.TOP, border=12)

        self.notesCtrl = wx.TextCtrl(
            self,
            value=notes,
            style=wx.TE_MULTILINE | wx.TE_READONLY | wx.TE_WORDWRAP,
            size=(480, 180),
        )
        mainSizer.Add(self.notesCtrl, proportion=1, flag=wx.ALL | wx.EXPAND, border=12)

        btnSizer = wx.BoxSizer(wx.HORIZONTAL)

        if releaseInfo.get("downloadUrl"):
            self.updateBtn = wx.Button(self, wx.ID_YES, label=_("&Update Now"))
            self.updateBtn.SetDefault()
            self.updateBtn.Bind(wx.EVT_BUTTON, self.onUpdateNow)
            btnSizer.Add(self.updateBtn, flag=wx.RIGHT, border=6)

        self.openPageBtn = wx.Button(self, label=_("&Open Release Page"))
        if not releaseInfo.get("downloadUrl"):
            self.openPageBtn.SetDefault()
        self.openPageBtn.Bind(wx.EVT_BUTTON, self.onOpenPage)
        btnSizer.Add(self.openPageBtn, flag=wx.RIGHT, border=6)

        self.skipBtn = wx.Button(self, label=_("&Skip This Version"))
        self.skipBtn.Bind(wx.EVT_BUTTON, self.onSkipVersion)
        btnSizer.Add(self.skipBtn, flag=wx.RIGHT, border=6)

        self.laterBtn = wx.Button(self, wx.ID_CANCEL, label=_("Remind Me &Later"))
        self.laterBtn.Bind(wx.EVT_BUTTON, self.onLater)
        btnSizer.Add(self.laterBtn)

        mainSizer.Add(btnSizer, flag=wx.ALL | wx.ALIGN_RIGHT, border=12)

        self.SetSizerAndFit(mainSizer)
        self.CentreOnScreen()
        self.Bind(wx.EVT_CLOSE, self.onLater)

        if hasattr(self, "updateBtn"):
            self.updateBtn.SetFocus()
        else:
            self.openPageBtn.SetFocus()

    def onUpdateNow(self, evt):
        self.EndModal(wx.ID_YES)

    def onOpenPage(self, evt):
        webbrowser.open(self.releaseInfo.get("htmlUrl") or GITHUB_RELEASES_URL)
        self.EndModal(wx.ID_CANCEL)

    def onSkipVersion(self, evt):
        ensureConfigSpec()
        if config is not None:
            config.conf[CONFIG_SECTION]["skippedVersion"] = self.releaseInfo["version"]
        self.EndModal(wx.ID_NO)

    def onLater(self, evt):
        self.EndModal(wx.ID_CANCEL)


def _downloadAndInstall(releaseInfo, currentVersion):
    """Downloads the .nvda-addon asset with a progress dialog and installs it via NVDA's addonHandler."""
    downloadUrl = releaseInfo.get("downloadUrl")
    if not downloadUrl:
        webbrowser.open(releaseInfo.get("htmlUrl") or GITHUB_RELEASES_URL)
        return

    gui.mainFrame.prePopup()
    progressDlg = wx.ProgressDialog(
        _("Downloading Spreadsheet Header Verbalizer Add-on"),
        _("Downloading version %s...") % releaseInfo["version"],
        maximum=100,
        parent=gui.mainFrame,
        style=wx.PD_APP_MODAL | wx.PD_AUTO_HIDE | wx.PD_CAN_ABORT,
    )

    cancelled = {"value": False}
    result = {"path": None, "error": None}

    def worker():
        tempPath = None
        try:
            fd, tempPath = tempfile.mkstemp(prefix="shv_nvda_update_", suffix=".nvda-addon")
            os.close(fd)
            req = urllib.request.Request(
                downloadUrl,
                headers={"User-Agent": "SpreadsheetHeaderVerbalizer-NVDA-AddOn/%s" % currentVersion},
            )
            ctx = _buildSslContext()
            with urllib.request.urlopen(req, timeout=60, context=ctx) as resp:
                totalSize = int(resp.headers.get("Content-Length") or releaseInfo.get("assetSize") or 0)
                downloaded = 0
                with open(tempPath, "wb") as outFile:
                    while True:
                        if cancelled["value"]:
                            break
                        chunk = resp.read(16384)
                        if not chunk:
                            break
                        outFile.write(chunk)
                        downloaded += len(chunk)
                        if totalSize > 0:
                            pct = min(99, int((downloaded * 100) / totalSize))
                            wx.CallAfter(_updateProgress, progressDlg, pct, cancelled)
                        else:
                            wx.CallAfter(_pulseProgress, progressDlg, cancelled)
            if cancelled["value"]:
                _safeRemove(tempPath)
                tempPath = None
            else:
                result["path"] = tempPath
        except Exception as e:
            log.error("Spreadsheet Header Verbalizer update download failed", exc_info=True)
            _safeRemove(tempPath)
            result["error"] = str(e)
        finally:
            wx.CallAfter(_finishDownload, progressDlg, result, cancelled, releaseInfo)

    threading.Thread(target=worker, daemon=True).start()


def _updateProgress(dlg, pct, cancelled):
    if not dlg:
        return
    try:
        keepGoing, _skip = dlg.Update(pct)
        if not keepGoing:
            cancelled["value"] = True
    except Exception:
        pass


def _pulseProgress(dlg, cancelled):
    if not dlg:
        return
    try:
        keepGoing, _skip = dlg.Pulse()
        if not keepGoing:
            cancelled["value"] = True
    except Exception:
        pass


def _safeRemove(path):
    if path and os.path.exists(path):
        try:
            os.remove(path)
        except Exception:
            pass


def _finishDownload(progressDlg, result, cancelled, releaseInfo):
    try:
        progressDlg.Destroy()
    except Exception:
        pass
    try:
        gui.mainFrame.postPopup()
    except Exception:
        pass

    if cancelled["value"]:
        return

    if result["error"] or not result["path"]:
        errMsg = result["error"] or _("Unknown download error.")
        res = gui.messageBox(
            _(
                "Could not download the Spreadsheet Header Verbalizer add-on update.\n\n"
                "Error: {error}\n\n"
                "Would you like to open the release page in your browser instead?"
            ).format(error=errMsg),
            _("Update Download Failed"),
            wx.YES_NO | wx.ICON_ERROR,
        )
        if res == wx.YES:
            webbrowser.open(releaseInfo.get("htmlUrl") or GITHUB_RELEASES_URL)
        return

    tempPath = result["path"]
    try:
        bundle = addonHandler.AddonBundle(tempPath)
        bundleName = (bundle.manifest.get("name") or "").strip()
        expectedName = getAddonName()
        allowedNames = {
            expectedName.lower(),
            "spreadsheetheaderverbalizer",
            "spreadsheetrowverbalizer",
            "googlesheetsrowverbalizer",
        }
        if bundleName and bundleName.lower() not in allowedNames:
            raise ValueError("Unexpected add-on bundle name: %s" % bundleName)

        for addon in addonHandler.getAvailableAddons():
            if addon.isPendingRemove:
                continue
            if addon.name.lower() == bundleName.lower() or isLegacySelfAddon(addon):
                addon.requestRemove()

        addonHandler.installAddonBundle(bundle)
        ensureConfigSpec()
        config.conf[CONFIG_SECTION]["skippedVersion"] = ""
    except Exception as e:
        log.error("Spreadsheet Header Verbalizer update installation failed", exc_info=True)
        gui.messageBox(
            _("Failed to install the downloaded update.\n\nError: %s") % str(e),
            _("Update Installation Failed"),
            wx.OK | wx.ICON_ERROR,
        )
        return
    finally:
        _safeRemove(tempPath)

    restartChoice = gui.messageBox(
        _(
            "Spreadsheet Header Verbalizer add-on version %s has been installed.\n\n"
            "NVDA must restart for the update to take effect. Would you like to restart NVDA now?"
        ) % releaseInfo["version"],
        _("Update Installed"),
        wx.YES_NO | wx.ICON_INFORMATION,
    )
    if restartChoice == wx.YES:
        core.restart()


def _showUpdateDialog(currentVersion, releaseInfo):
    global _updateDialogOpen
    if _updateDialogOpen:
        return
    _updateDialogOpen = True
    try:
        gui.mainFrame.prePopup()
        try:
            dlg = UpdateAvailableDialog(gui.mainFrame, currentVersion, releaseInfo)
            try:
                choice = dlg.ShowModal()
            finally:
                dlg.Destroy()
        finally:
            gui.mainFrame.postPopup()

        if choice == wx.ID_YES:
            _downloadAndInstall(releaseInfo, currentVersion)
    finally:
        _updateDialogOpen = False


def _recordLastUpdateCheck(ts):
    try:
        ensureConfigSpec()
        config.conf[CONFIG_SECTION]["lastUpdateCheck"] = int(ts)
    except Exception:
        pass


def checkForUpdates(manual=False):
    """Checks GitHub Releases in a background thread for a newer version of the add-on."""
    global _checkInProgress
    if globalVars is not None and globalVars.appArgs.secure:
        return

    ensureConfigSpec()
    if not manual and config is not None and not config.conf[CONFIG_SECTION]["autoCheckUpdates"]:
        return

    with _checkLock:
        if _checkInProgress:
            if manual and gui is not None:
                wx.CallAfter(
                    gui.messageBox,
                    _("An update check is already in progress."),
                    _("Spreadsheet Header Verbalizer Add-on Updates"),
                    wx.OK | wx.ICON_INFORMATION,
                )
            return
        _checkInProgress = True

    currentVersion = getCurrentVersion()

    def worker():
        global _checkInProgress
        try:
            releaseInfo = fetchLatestRelease(currentVersion)
            if releaseInfo is None:
                if manual and gui is not None:
                    wx.CallAfter(
                        gui.messageBox,
                        _("No releases are published yet. You are using version %s.") % currentVersion,
                        _("Spreadsheet Header Verbalizer Add-on Updates"),
                        wx.OK | wx.ICON_INFORMATION,
                    )
                return

            if gui is not None:
                wx.CallAfter(_recordLastUpdateCheck, int(time.time()))
            latestVersion = releaseInfo["version"]

            if not isNewerVersion(latestVersion, currentVersion):
                if manual and gui is not None:
                    wx.CallAfter(
                        gui.messageBox,
                        _("You are already using the latest version of the Spreadsheet Header Verbalizer add-on (%s).") % currentVersion,
                        _("Spreadsheet Header Verbalizer Add-on Updates"),
                        wx.OK | wx.ICON_INFORMATION,
                    )
                return

            skippedVersion = ""
            if config is not None:
                skippedVersion = (config.conf[CONFIG_SECTION]["skippedVersion"] or "").strip()
            if not manual and skippedVersion and normalizeVersionString(skippedVersion) == latestVersion:
                return

            if gui is not None:
                wx.CallAfter(_showUpdateDialog, currentVersion, releaseInfo)
        except Exception as e:
            log.warning("Spreadsheet Header Verbalizer update check failed: %s", e)
            if manual and gui is not None:
                wx.CallAfter(
                    gui.messageBox,
                    _("Could not check for updates right now.\n\nError: %s") % str(e),
                    _("Spreadsheet Header Verbalizer Add-on Updates"),
                    wx.OK | wx.ICON_ERROR,
                )
        finally:
            with _checkLock:
                _checkInProgress = False

    threading.Thread(target=worker, daemon=True).start()
