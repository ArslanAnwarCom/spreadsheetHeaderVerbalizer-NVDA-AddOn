# -*- coding: UTF-8 -*-
# NVDA Add-on: Spreadsheet Row Verbalizer
# Author: Arslan Anwar
# License: GNU General Public License v2 (or later)

"""
GitHub Releases auto-updater for Spreadsheet Row Verbalizer.

Checks https://api.github.com/repos/arslananwarcom/spreadsheetRowVerbalizer/releases/latest
on a background thread, compares semantic versions, prompts the user via an accessible
NVDA dialog, and downloads + installs the .nvda-addon bundle via addonHandler.
"""

from dataclasses import dataclass
import json
import os
import re
import tempfile
import threading
import time
from typing import Optional, Tuple
import urllib.error
import urllib.request

try:
    import addonHandler
    import core
    import globalVars
    import gui
    import logHandler
    import ui
    import wx
    addonHandler.initTranslation()
except ImportError:
    addonHandler = None
    core = None
    globalVars = None
    gui = None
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
    wx = None
    _ = lambda s: s

from .verbalizer import debugLog

GITHUB_OWNER = "arslananwarcom"
GITHUB_REPO = "spreadsheetHeaderVerbalizer-NVDA-AddOn"
GITHUB_LATEST_RELEASE_URL = (
    f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/releases/latest"
)
ADDON_NAME = "spreadsheetHeaderVerbalizer"
CHECK_INTERVAL_SECONDS = 24 * 60 * 60  # 24 hours between automatic checks
HTTP_TIMEOUT_SECONDS = 12


@dataclass
class ReleaseInfo:
    """Metadata for a GitHub release containing an .nvda-addon asset."""
    version: str
    downloadUrl: str
    assetName: str
    releaseNotes: str = ""


def parseVersion(versionStr: str) -> Tuple[int, ...]:
    """
    Parses a version string like 'v1.2.3' or '1.0.0' into a comparable integer tuple.
    """
    if not versionStr:
        return (0,)
    clean = versionStr.strip().lstrip("vV")
    parts = re.findall(r"\d+", clean)
    if not parts:
        return (0,)
    return tuple(int(p) for p in parts)


def isNewerVersion(latestStr: str, currentStr: str) -> bool:
    """Returns True if latestStr represents a strictly newer version than currentStr."""
    latest = parseVersion(latestStr)
    current = parseVersion(currentStr)
    maxLen = max(len(latest), len(current))
    latestPadded = latest + (0,) * (maxLen - len(latest))
    currentPadded = current + (0,) * (maxLen - len(current))
    return latestPadded > currentPadded


def extractReleaseInfo(releaseJson: dict) -> Optional[ReleaseInfo]:
    """
    Extracts version and .nvda-addon download URL from a GitHub Releases API JSON payload.
    """
    if not isinstance(releaseJson, dict):
        return None
    if releaseJson.get("draft") or releaseJson.get("prerelease"):
        return None

    tagName = str(releaseJson.get("tag_name") or releaseJson.get("name") or "").strip()
    if not tagName:
        return None

    assets = releaseJson.get("assets") or []
    for asset in assets:
        if not isinstance(asset, dict):
            continue
        assetName = str(asset.get("name") or "")
        downloadUrl = str(asset.get("browser_download_url") or "")
        if assetName.lower().endswith(".nvda-addon") and downloadUrl:
            return ReleaseInfo(
                version=tagName.lstrip("vV"),
                downloadUrl=downloadUrl,
                assetName=assetName,
                releaseNotes=str(releaseJson.get("body") or ""),
            )
    return None


def getCurrentAddonVersion() -> str:
    """Returns the installed version of this add-on from NVDA's addonHandler."""
    if addonHandler is not None:
        try:
            addon = addonHandler.getCodeAddon()
            if addon and addon.manifest:
                return str(addon.manifest.get("version", "1.0.0"))
        except Exception:
            pass
    return "1.0.0"


def _getStatePath() -> str:
    if globalVars and getattr(globalVars, "appArgs", None):
        cfgDir = getattr(globalVars.appArgs, "configPath", None)
        if cfgDir:
            return os.path.join(cfgDir, f"{ADDON_NAME}_update_state.json")
    return os.path.join(os.path.expanduser("~"), f".{ADDON_NAME}_update_state.json")


class GitHubAutoUpdater:
    """
    Manages automatic (throttled) and manual update checks against GitHub Releases.
    """

    def __init__(self, currentVersion: Optional[str] = None, statePath: Optional[str] = None):
        self._currentVersion = currentVersion or getCurrentAddonVersion()
        self._statePath = statePath or _getStatePath()
        self._checking = False
        self._startupTimer = None

    def _shouldAutoCheck(self) -> bool:
        try:
            if os.path.isfile(self._statePath):
                with open(self._statePath, "r", encoding="utf-8") as f:
                    data = json.load(f)
                lastCheck = float(data.get("lastCheck", 0))
                if (time.time() - lastCheck) < CHECK_INTERVAL_SECONDS:
                    return False
        except Exception:
            pass
        return True

    def _recordCheckTime(self):
        try:
            parentDir = os.path.dirname(self._statePath)
            if parentDir and not os.path.isdir(parentDir):
                os.makedirs(parentDir, exist_ok=True)
            with open(self._statePath, "w", encoding="utf-8") as f:
                json.dump({"lastCheck": time.time()}, f)
        except Exception as e:
            debugLog(f"Updater: failed to save state: {e}")

    def scheduleStartupCheck(self, delaySeconds: float = 8.0):
        """Schedules a single background update check shortly after NVDA startup."""
        if not self._shouldAutoCheck():
            return
        self.cancelStartupCheck()
        self._startupTimer = threading.Timer(delaySeconds, self.checkForUpdates, kwargs={"manual": False})
        self._startupTimer.daemon = True
        self._startupTimer.start()

    def cancelStartupCheck(self):
        if self._startupTimer is not None:
            try:
                self._startupTimer.cancel()
            except Exception:
                pass
            self._startupTimer = None

    def fetchLatestRelease(self) -> Optional[ReleaseInfo]:
        """Synchronously fetches the latest release metadata from GitHub."""
        req = urllib.request.Request(
            GITHUB_LATEST_RELEASE_URL,
            headers={
                "Accept": "application/vnd.github+json",
                "User-Agent": f"{ADDON_NAME}/{self._currentVersion}",
            },
        )
        with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT_SECONDS) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
        return extractReleaseInfo(payload)

    def checkForUpdates(self, manual: bool = True):
        """Starts a background thread to check GitHub for a newer release."""
        if self._checking:
            if manual:
                ui.message(_("Update check is already in progress."))
            return

        self._checking = True
        if manual:
            ui.message(_("Checking for Spreadsheet Row Verbalizer updates..."))

        thread = threading.Thread(
            target=self._checkWorker,
            args=(manual,),
            daemon=True,
        )
        thread.start()

    def _checkWorker(self, manual: bool):
        try:
            release = self.fetchLatestRelease()
            self._recordCheckTime()

            if release is None:
                if manual:
                    self._notifyMessage(
                        _("No release package was found on GitHub for Spreadsheet Row Verbalizer."),
                        _("Spreadsheet Row Verbalizer Update"),
                    )
                return

            if isNewerVersion(release.version, self._currentVersion):
                debugLog(
                    f"Updater: new version {release.version} available (current {self._currentVersion})"
                )
                self._promptAndInstall(release)
            elif manual:
                self._notifyMessage(
                    _(
                        f"Spreadsheet Row Verbalizer is up to date (version {self._currentVersion})."
                    ),
                    _("Spreadsheet Row Verbalizer Update"),
                )
        except urllib.error.HTTPError as e:
            debugLog(f"Updater HTTP error: {e.code} {e.reason}")
            if manual:
                msg = (
                    _("No published releases found on GitHub yet.")
                    if e.code == 404
                    else _(f"Could not check for updates (HTTP {e.code}).")
                )
                self._notifyMessage(msg, _("Update Check Failed"))
        except Exception as e:
            debugLog(f"Updater error: {e}")
            if manual:
                self._notifyMessage(
                    _(f"Could not check for updates: {e}"),
                    _("Update Check Failed"),
                )
        finally:
            self._checking = False

    def _notifyMessage(self, message: str, title: str):
        if wx is not None and gui is not None:
            wx.CallAfter(gui.messageBox, message, title, wx.OK | wx.ICON_INFORMATION)
        else:
            ui.message(message)

    def _promptAndInstall(self, release: ReleaseInfo):
        if wx is None or gui is None:
            ui.message(
                _(f"Update available: Spreadsheet Row Verbalizer {release.version}.")
            )
            return

        def _ask():
            res = gui.messageBox(
                _(
                    f"A new version ({release.version}) of Spreadsheet Row Verbalizer is available "
                    f"(you currently have {self._currentVersion}).\n\n"
                    "Would you like to download and install it now?"
                ),
                _("Spreadsheet Row Verbalizer Update"),
                wx.YES_NO | wx.ICON_QUESTION,
            )
            if res == wx.YES:
                ui.message(_("Downloading Spreadsheet Row Verbalizer update..."))
                t = threading.Thread(
                    target=self._downloadAndInstallWorker,
                    args=(release,),
                    daemon=True,
                )
                t.start()

        wx.CallAfter(_ask)

    def _downloadAndInstallWorker(self, release: ReleaseInfo):
        tempPath = os.path.join(tempfile.gettempdir(), release.assetName)
        try:
            req = urllib.request.Request(
                release.downloadUrl,
                headers={"User-Agent": f"{ADDON_NAME}/{self._currentVersion}"},
            )
            with urllib.request.urlopen(req, timeout=30) as resp, open(tempPath, "wb") as out:
                while True:
                    chunk = resp.read(65536)
                    if not chunk:
                        break
                    out.write(chunk)

            if addonHandler is None:
                return

            bundle = addonHandler.AddonBundle(tempPath)
            addonHandler.installAddonBundle(bundle)
            debugLog(f"Updater: installed {release.assetName} successfully.")

            def _askRestart():
                res = gui.messageBox(
                    _(
                        f"Spreadsheet Row Verbalizer {release.version} has been installed.\n\n"
                        "NVDA must be restarted for the update to take effect. Restart NVDA now?"
                    ),
                    _("Update Installed"),
                    wx.YES_NO | wx.ICON_INFORMATION,
                )
                if res == wx.YES and core is not None:
                    core.restart()

            if wx is not None and gui is not None:
                wx.CallAfter(_askRestart)
        except Exception as e:
            debugLog(f"Updater install failed: {e}")
            self._notifyMessage(
                _(f"Failed to download or install update: {e}"),
                _("Update Error"),
            )
        finally:
            try:
                if os.path.isfile(tempPath):
                    os.remove(tempPath)
            except Exception:
                pass
