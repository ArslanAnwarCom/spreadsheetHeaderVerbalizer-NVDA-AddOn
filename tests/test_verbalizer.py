import unittest
import re

# Application names
CHROME_APP_NAMES = frozenset({"chrome", "googlechrome", "chromium", "brave", "msedge"})

from tests import addon_path  # noqa: F401  (makes globalPlugins importable)
from globalPlugins.spreadsheetHeaderVerbalizer.verbalizer import (
    RE_VERBALIZE_SUBMENU,
    RE_ROW_STOP,
    RE_ROW_START,
    RE_ROW1_STOP,
    RE_ROW1_START,
    getRowFromMenuItem,
    getMnemonic,
)

# Mock NVDA Objects
class MockAppModule:
    def __init__(self, appName):
        self.appName = appName

class MockNVDAObject:
    def __init__(self, name="", role=None, value="", parent=None, children=None, appName="chrome", rootName="", ia2Attrs=None):
        self.name = name
        self.role = role
        self.value = value
        self.parent = parent
        self.children = children or []
        self.appModule = MockAppModule(appName) if appName else None
        self._rootName = rootName
        self.IA2Attributes = ia2Attrs or {}
        self.windowHandle = 12345
        for c in self.children:
            c.parent = self

    @property
    def rootNVDAObject(self):
        if self._rootName:
            return MockNVDAObject(name=self._rootName, appName=self.appModule.appName if self.appModule else "")
        if self.parent:
            return self.parent.rootNVDAObject
        return self

def isChrome(obj):
    if not obj:
        return False
    appModule = getattr(obj, "appModule", None)
    if not appModule:
        return False
    appName = getattr(appModule, "appName", "").lower()
    return appName in CHROME_APP_NAMES

def isGoogleSheets(obj):
    if not isChrome(obj):
        return False
    
    # 1. Check root window title
    root = getattr(obj, "rootNVDAObject", None)
    rootName = (getattr(root, "name", "") or "").lower()
    if "google sheets" in rootName or "google spreadsheet" in rootName:
        return True
    
    # 2. Check document ancestors
    curr = obj
    while curr:
        role = getattr(curr, "role", None)
        if role in ("document", "application"):
            name = (getattr(curr, "name", "") or "").lower()
            if "google sheets" in name or "google spreadsheet" in name:
                return True
            val = (getattr(curr, "value", "") or "").lower()
            if "docs.google.com/spreadsheets" in val:
                return True
            ia2Attrs = getattr(curr, "IA2Attributes", None)
            if isinstance(ia2Attrs, dict) and "docs.google.com/spreadsheets" in ia2Attrs.get("url", "").lower():
                return True
            break
        curr = getattr(curr, "parent", None)
    
    return False

def getGoogleSheetsDocId(obj):
    if not isGoogleSheets(obj):
        return None
    
    curr = obj
    while curr:
        role = getattr(curr, "role", None)
        if role in ("document", "application"):
            url = getattr(curr, "value", "") or ""
            if "spreadsheets/d/" in url:
                m = re.search(r"spreadsheets/d/([a-zA-Z0-9-_]+)", url)
                if m:
                    return m.group(1)
                return url
            ia2Attrs = getattr(curr, "IA2Attributes", None)
            if isinstance(ia2Attrs, dict):
                ia2Url = ia2Attrs.get("url", "")
                if "spreadsheets/d/" in ia2Url:
                    m = re.search(r"spreadsheets/d/([a-zA-Z0-9-_]+)", ia2Url)
                    if m:
                        return m.group(1)
                    return ia2Url
            docName = getattr(curr, "name", "") or ""
            if docName:
                return f"{docName}_{getattr(curr, 'windowHandle', 0)}"
            break
        curr = getattr(curr, "parent", None)
    
    root = getattr(obj, "rootNVDAObject", None)
    if root:
        rootName = getattr(root, "name", "") or ""
        return f"{rootName}_{getattr(root, 'windowHandle', 0)}"
    return None


class TestGoogleSheetsDetection(unittest.TestCase):
    def test_chrome_detection(self):
        obj_chrome = MockNVDAObject(appName="chrome")
        obj_brave = MockNVDAObject(appName="brave")
        obj_edge = MockNVDAObject(appName="msedge")
        obj_notepad = MockNVDAObject(appName="notepad")
        obj_none = MockNVDAObject(appName=None)

        self.assertTrue(isChrome(obj_chrome))
        self.assertTrue(isChrome(obj_brave))
        self.assertTrue(isChrome(obj_edge))
        self.assertFalse(isChrome(obj_notepad))
        self.assertFalse(isChrome(obj_none))

    def test_google_sheets_detection_by_title(self):
        doc = MockNVDAObject(name="Quarterly Budget - Google Sheets", role="document", appName="chrome", rootName="Quarterly Budget - Google Sheets - Google Chrome")
        cell = MockNVDAObject(name="A1", role="cell", parent=doc, appName="chrome")

        self.assertTrue(isGoogleSheets(cell))
        self.assertEqual(getGoogleSheetsDocId(cell), f"Quarterly Budget - Google Sheets_{doc.windowHandle}")

    def test_google_sheets_detection_by_url(self):
        doc = MockNVDAObject(name="Untitled spreadsheet", role="document", value="https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms/edit", appName="chrome")
        cell = MockNVDAObject(name="B2", role="cell", parent=doc, appName="chrome")

        self.assertTrue(isGoogleSheets(cell))
        self.assertEqual(getGoogleSheetsDocId(cell), "1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms")

    def test_non_sheets_page_in_chrome(self):
        doc = MockNVDAObject(name="GitHub: Where the world builds software", role="document", value="https://github.com", appName="chrome", rootName="GitHub - Google Chrome")
        link = MockNVDAObject(name="Pull requests", role="link", parent=doc, appName="chrome")

        self.assertFalse(isGoogleSheets(link))
        self.assertIsNone(getGoogleSheetsDocId(link))

    def test_outside_chrome(self):
        excel_cell = MockNVDAObject(name="A1", role="cell", appName="excel", rootName="Book1 - Excel")
        self.assertFalse(isGoogleSheets(excel_cell))
        self.assertIsNone(getGoogleSheetsDocId(excel_cell))

    def test_menu_regex_matching(self):
        # Verbalize submenu item
        self.assertTrue(bool(RE_VERBALIZE_SUBMENU.search("Verbalize to screen reader")))
        self.assertTrue(bool(RE_VERBALIZE_SUBMENU.search("Verbalize to screen reader >")))
        self.assertTrue(bool(RE_VERBALIZE_SUBMENU.search("Verbalize")))

        # Disabled state items: Row 1, Row 2, Row 10
        self.assertTrue(bool(RE_ROW_START.search("Verbalize row 1 on column changes")))
        self.assertTrue(bool(RE_ROW_START.search("Verbalize row 2 on column changes w")))
        self.assertTrue(bool(RE_ROW_START.search("Verbalize row 10 on column changes")))
        self.assertEqual(getRowFromMenuItem("Verbalize row 1 on column changes", isStop=False), "1")
        self.assertEqual(getRowFromMenuItem("Verbalize row 2 on column changes w", isStop=False), "2")
        self.assertEqual(getRowFromMenuItem("Verbalize row 10 on column changes", isStop=False), "10")

        # Enabled state items: Stop verbalizing row 1, row 2, etc.
        self.assertTrue(bool(RE_ROW_STOP.search("Stop verbalizing row 1")))
        self.assertTrue(bool(RE_ROW_STOP.search("Stop verbalizing row 2 w")))
        self.assertTrue(bool(RE_ROW_STOP.search("Stop verbalizing row")))
        self.assertEqual(getRowFromMenuItem("Stop verbalizing row 1", isStop=True), "1")
        self.assertEqual(getRowFromMenuItem("Stop verbalizing row 2 w", isStop=True), "2")
        self.assertEqual(getRowFromMenuItem("Stop verbalizing row", isStop=True), "1")

        # Verify other verbalize items don't trigger row regexes
        self.assertFalse(bool(RE_ROW_START.search("Verbalize row r Ctrl+Alt+Shift+R")))
        self.assertFalse(bool(RE_ROW_STOP.search("Verbalize row r Ctrl+Alt+Shift+R")))

        col_item = "Verbalize column A on row changes"
        self.assertFalse(bool(RE_ROW_START.search(col_item)))
        self.assertFalse(bool(RE_ROW_STOP.search(col_item)))

        stop_col_item = "Stop verbalizing column A"
        self.assertFalse(bool(RE_ROW_START.search(stop_col_item)))
        self.assertFalse(bool(RE_ROW_STOP.search(stop_col_item)))

    def test_cell_coordinate_parsing(self):
        from globalPlugins.spreadsheetHeaderVerbalizer.verbalizer import parseCellCoord
        col, row = parseCellCoord("A1")
        self.assertEqual((col, row), ("A", 1))

        col, row = parseCellCoord("B5")
        self.assertEqual((col, row), ("B", 5))

        col, row = parseCellCoord("C10: 2500")
        self.assertEqual((col, row), ("C", 10))

        col, row = parseCellCoord("AA12 12000")
        self.assertEqual((col, row), ("AA", 12))

        col, row = parseCellCoord("YouTube Uploading log.xlsx")
        self.assertEqual((col, row), (None, None))

    def test_mnemonic_extraction(self):
        self.assertEqual(getMnemonic("Verbalize row 4 on column changes w"), "w")
        self.assertEqual(getMnemonic("Stop verbalizing row 1 w"), "w")
        self.assertEqual(getMnemonic("Stop verbalizing row 3 w"), "w")
        self.assertEqual(getMnemonic("Verbalize to screen reader s ►"), "s")
        self.assertEqual(getMnemonic("Verbalize number formatting n"), "n")
        self.assertEqual(getMnemonic("Always verbalize options v ►"), "v")
        self.assertEqual(getMnemonic("Verbalize cell characters c"), "c")
        self.assertEqual(getMnemonic("Verbalize column A on row changes u"), "u")
        self.assertIsNone(getMnemonic(""))

if __name__ == "__main__":
    unittest.main()
