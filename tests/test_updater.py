import os
import tempfile
import unittest
from unittest.mock import patch

from globalPlugins.spreadsheetHeaderVerbalizer.updater import (
    GitHubAutoUpdater,
    extractReleaseInfo,
    isNewerVersion,
    parseVersion,
)


class TestGitHubUpdater(unittest.TestCase):
    def test_parse_and_compare_versions(self):
        self.assertEqual(parseVersion("v1.0.0"), (1, 0, 0))
        self.assertEqual(parseVersion("1.2.3"), (1, 2, 3))
        self.assertTrue(isNewerVersion("v1.0.1", "1.0.0"))
        self.assertTrue(isNewerVersion("1.1.0", "1.0.9"))
        self.assertFalse(isNewerVersion("1.0.0", "1.0.0"))
        self.assertFalse(isNewerVersion("0.9.9", "1.0.0"))

    def test_extract_release_info(self):
        payload = {
            "tag_name": "v1.1.0",
            "draft": False,
            "prerelease": False,
            "body": "Bug fixes and improvements.",
            "assets": [
                {
                    "name": "spreadsheetRowVerbalizer-1.1.0.nvda-addon",
                    "browser_download_url": "https://github.com/arslananwarcom/spreadsheetRowVerbalizer/releases/download/v1.1.0/spreadsheetRowVerbalizer-1.1.0.nvda-addon",
                }
            ],
        }
        info = extractReleaseInfo(payload)
        self.assertIsNotNone(info)
        self.assertEqual(info.version, "1.1.0")
        self.assertEqual(info.assetName, "spreadsheetRowVerbalizer-1.1.0.nvda-addon")
        self.assertTrue(info.downloadUrl.endswith(".nvda-addon"))

    def test_skips_draft_and_prerelease(self):
        self.assertIsNone(extractReleaseInfo({"tag_name": "v1.1.0", "draft": True, "assets": []}))
        self.assertIsNone(extractReleaseInfo({"tag_name": "v1.1.0", "prerelease": True, "assets": []}))

    def test_throttled_auto_check_and_worker(self):
        with tempfile.TemporaryDirectory() as tmp:
            statePath = os.path.join(tmp, "update_state.json")
            updater = GitHubAutoUpdater(currentVersion="1.0.0", statePath=statePath)
            self.assertTrue(updater._shouldAutoCheck())

            fakeRelease = extractReleaseInfo(
                {
                    "tag_name": "v1.0.0",
                    "assets": [
                        {
                            "name": "spreadsheetRowVerbalizer-1.0.0.nvda-addon",
                            "browser_download_url": "https://example.com/a.nvda-addon",
                        }
                    ],
                }
            )
            with patch.object(updater, "fetchLatestRelease", return_value=fakeRelease):
                with patch.object(updater, "_notifyMessage") as mockNotify:
                    updater._checkWorker(manual=True)
                    mockNotify.assert_called_once()
                    self.assertIn("up to date", mockNotify.call_args[0][0])

            # After checking, auto-check should be throttled for 24h
            self.assertFalse(updater._shouldAutoCheck())


if __name__ == "__main__":
    unittest.main()
