import unittest

from tests import addon_path  # noqa: F401  (makes globalPlugins importable)
from globalPlugins.spreadsheetHeaderVerbalizer.updater import (
    isLegacySelfAddon,
    isNewerVersion,
    normalizeVersionString,
    parseReleasePayload,
    parseVersion,
)


class MockAddon:
    def __init__(self, name):
        self.name = name


class TestGitHubUpdater(unittest.TestCase):
    def test_normalize_and_parse_versions(self):
        self.assertEqual(normalizeVersionString("v1.0.1"), "1.0.1")
        self.assertEqual(normalizeVersionString("V1.2.3"), "1.2.3")
        self.assertEqual(parseVersion("v1.0.0"), (1, 0, 0))
        self.assertEqual(parseVersion("1.2.10"), (1, 2, 10))

    def test_is_newer_version(self):
        self.assertTrue(isNewerVersion("v1.0.2", "1.0.1"))
        self.assertTrue(isNewerVersion("1.1.0", "1.0.9"))
        self.assertFalse(isNewerVersion("1.0.1", "1.0.1"))
        self.assertFalse(isNewerVersion("1.0.0", "1.0.1"))

    def test_parse_release_payload(self):
        payload = {
            "tag_name": "v1.0.2",
            "name": "v1.0.2",
            "draft": False,
            "prerelease": False,
            "body": "Bug fixes and improvements.",
            "html_url": "https://github.com/ArslanAnwarCom/spreadsheetHeaderVerbalizer-NVDA-AddOn/releases/tag/v1.0.2",
            "assets": [
                {
                    "name": "spreadsheetHeaderVerbalizer-1.0.2.nvda-addon",
                    "browser_download_url": "https://github.com/ArslanAnwarCom/spreadsheetHeaderVerbalizer-NVDA-AddOn/releases/download/v1.0.2/spreadsheetHeaderVerbalizer-1.0.2.nvda-addon",
                    "size": 19500,
                }
            ],
        }
        info = parseReleasePayload(payload)
        self.assertIsNotNone(info)
        self.assertEqual(info["version"], "1.0.2")
        self.assertEqual(info["assetName"], "spreadsheetHeaderVerbalizer-1.0.2.nvda-addon")
        self.assertEqual(info["assetSize"], 19500)
        self.assertEqual(info["notes"], "Bug fixes and improvements.")
        self.assertTrue(info["downloadUrl"].endswith(".nvda-addon"))

    def test_skips_draft_and_prerelease(self):
        self.assertIsNone(parseReleasePayload({"tag_name": "v1.1.0", "draft": True, "assets": []}))
        self.assertIsNone(parseReleasePayload({"tag_name": "v1.1.0", "prerelease": True, "assets": []}))

    def test_legacy_self_addon_detection(self):
        self.assertTrue(isLegacySelfAddon(MockAddon("googleSheetsRowVerbalizer")))
        self.assertTrue(isLegacySelfAddon(MockAddon("spreadsheetRowVerbalizer")))
        self.assertFalse(isLegacySelfAddon(MockAddon("spreadsheetHeaderVerbalizer")))


if __name__ == "__main__":
    unittest.main()
