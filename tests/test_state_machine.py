import unittest
import re

# Mock classes for testing NVDA interactions
class MockGesture:
    def __init__(self, keyName, tracker):
        self.keyName = keyName
        self.tracker = tracker

    def send(self):
        self.tracker.recordKey(self.keyName)

class KeyTracker:
    def __init__(self):
        self.keys = []

    def recordKey(self, key):
        self.keys.append(key)

    def clear(self):
        self.keys.clear()

class MockAppModule:
    def __init__(self, appName):
        self.appName = appName

class MockNVDAObject:
    def __init__(self, name="", role=None, value="", parent=None, children=None, appName="chrome", rootName=""):
        self.name = name
        self.role = role
        self.value = value
        self.parent = parent
        self.children = children or []
        self.appModule = MockAppModule(appName) if appName else None
        self._rootName = rootName
        self.windowHandle = 1001
        for c in self.children:
            c.parent = self

    @property
    def rootNVDAObject(self):
        if self._rootName:
            return MockNVDAObject(name=self._rootName, appName=self.appModule.appName if self.appModule else "")
        if self.parent:
            return self.parent.rootNVDAObject
        return self

# State machine simulation
from tests import addon_path  # noqa: F401  (makes globalPlugins importable)
from globalPlugins.spreadsheetHeaderVerbalizer.verbalizer import (
    CHROME_APP_NAMES,
    RE_VERBALIZE_SUBMENU,
    RE_ROW_STOP,
    RE_ROW_START,
    RE_ROW1_STOP,
    RE_ROW1_START,
    getRowFromMenuItem,
)

class SimulatedVerbalizer:
    def __init__(self, keyTracker):
        self.tracker = keyTracker
        self.messages = []
        self.verifiedDocs = set()
        self.logWarnings = []

    def uiMessage(self, msg):
        self.messages.append(msg)

    def logWarn(self, msg):
        self.logWarnings.append(msg)

    def isChrome(self, obj):
        if not obj or not obj.appModule:
            return False
        return obj.appModule.appName.lower() in CHROME_APP_NAMES

    def isGoogleSheets(self, obj):
        if not self.isChrome(obj):
            return False
        root = obj.rootNVDAObject
        if "google sheets" in (root.name or "").lower():
            return True
        curr = obj
        while curr:
            if curr.role in ("document", "application"):
                if "google sheets" in (curr.name or "").lower() or "spreadsheets" in (curr.value or "").lower():
                    return True
                break
            curr = curr.parent
        return False

    def getDocId(self, obj):
        if not self.isGoogleSheets(obj):
            return None
        curr = obj
        while curr:
            if curr.role in ("document", "application"):
                url = curr.value or ""
                m = re.search(r"spreadsheets/d/([a-zA-Z0-9-_]+)", url)
                if m:
                    return m.group(1)
                return f"{curr.name}_{curr.windowHandle}"
            curr = curr.parent
        return f"{obj.rootNVDAObject.name}_{obj.windowHandle}"

    def run(self, focusObj, menuHierarchy=None, isManual=False):
        """
        Executes the verbalizer flow against a simulated environment.
        menuHierarchy is a simulated menu structure:
        {
           'menu': ['Braille support', 'Screen reader support', 'Verbalize to screen reader', 'Speak selection'],
           'submenu': ['Verbalize row 1 on column changes', 'Verbalize column A on row changes']
        }
        """
        if not self.isGoogleSheets(focusObj):
            if isManual:
                self.uiMessage("Not in a Google Sheets document.")
            return "NOT_SHEETS"

        docId = self.getDocId(focusObj)

        # Step 1: Open menu (or check if already open)
        isAlreadyMenu = focusObj.role in ("menuitem", "popupmenu", "menu")
        if not isAlreadyMenu:
            self.tracker.recordKey("alt+shift+a")

        if not menuHierarchy:
            # Menu failed to open (e.g. screen reader support off)
            self.tracker.recordKey("escape")
            self.logWarn("Menu failed to open")
            if isManual:
                self.uiMessage("Google Sheets verbalization state could not be determined.")
            return "MENU_NOT_OPENED"

        # Step 2: In accessibility menu, find "Verbalize to screen reader"
        mainMenuItems = menuHierarchy.get("menu", [])
        verbalizeFound = False
        for item in mainMenuItems:
            if RE_VERBALIZE_SUBMENU.search(item):
                verbalizeFound = True
                break
            self.tracker.recordKey("downArrow")

        if not verbalizeFound:
            self.tracker.recordKey("escape")
            self.tracker.recordKey("escape")
            self.logWarn("Verbalize submenu item not found in Accessibility menu")
            self.uiMessage("Google Sheets verbalization state could not be determined.")
            return "STRUCTURE_CHANGED"

        # Step 3: Open submenu
        self.tracker.recordKey("rightArrow")

        # Step 4: Inspect submenu
        submenuItems = menuHierarchy.get("submenu", [])
        
        # Check enabled state
        for item in submenuItems:
            if RE_ROW_STOP.search(item):
                rowNum = getRowFromMenuItem(item, isStop=True)
                if not isManual:
                    # Automatic check on sheet load: preserve setting and close menu
                    self.tracker.recordKey("escape")
                    self.tracker.recordKey("escape")
                    self.verifiedDocs.add(docId)
                    return "ALREADY_ENABLED"
                else:
                    # Manual shortcut: press Stop verbalizing button
                    self.tracker.recordKey("enter")
                    self.verifiedDocs.discard(docId)
                    self.uiMessage(f"Stop verbalizing row {rowNum} on column changes.")
                    return "STOPPED_SUCCESS"

        # Check disabled state
        for item in submenuItems:
            if RE_ROW_START.search(item) and not RE_ROW_STOP.search(item):
                # DISABLED: ACTIVATE IT
                rowNum = getRowFromMenuItem(item, isStop=False)
                self.tracker.recordKey("enter")
                self.verifiedDocs.add(docId)
                self.uiMessage(f"Verbalize row {rowNum} on column changes enabled.")
                return "ENABLED_SUCCESS"

        # Neither found!
        self.tracker.recordKey("escape")
        self.tracker.recordKey("escape")
        self.logWarn("Neither start nor stop row verbalization found in submenu")
        self.uiMessage("Google Sheets verbalization state could not be determined.")
        return "UNKNOWN_STATE"


class TestStateMachineScenarios(unittest.TestCase):
    def setUp(self):
        self.tracker = KeyTracker()
        self.sim = SimulatedVerbalizer(self.tracker)

    def test_case_1_opened_and_disabled(self):
        doc = MockNVDAObject(name="Sheet1 - Google Sheets", role="document", value="https://docs.google.com/spreadsheets/d/abc123/edit", rootName="Sheet1 - Google Sheets - Google Chrome")
        cell = MockNVDAObject(name="A1", role="cell", parent=doc)

        menuHierarchy = {
            'menu': ['Screen reader support', 'Braille support', 'Verbalize to screen reader'],
            'submenu': ['Verbalize row 1 on column changes', 'Verbalize column A on row changes']
        }

        res = self.sim.run(cell, menuHierarchy, isManual=True)
        self.assertEqual(res, "ENABLED_SUCCESS")
        self.assertIn("enter", self.tracker.keys)
        self.assertNotIn("escape", self.tracker.keys)
        self.assertIn("Verbalize row 1 on column changes enabled.", self.sim.messages)
        self.assertIn("abc123", self.sim.verifiedDocs)

    def test_case_2_opened_and_already_enabled_manual_stops(self):
        doc = MockNVDAObject(name="Sheet1 - Google Sheets", role="document", value="https://docs.google.com/spreadsheets/d/abc123/edit", rootName="Sheet1 - Google Sheets - Google Chrome")
        cell = MockNVDAObject(name="A1", role="cell", parent=doc)

        menuHierarchy = {
            'menu': ['Screen reader support', 'Braille support', 'Verbalize to screen reader'],
            'submenu': ['Stop verbalizing row 1', 'Verbalize column A on row changes']
        }

        # In manual mode, pressing shortcut presses Enter on Stop verbalizing button
        res = self.sim.run(cell, menuHierarchy, isManual=True)
        self.assertEqual(res, "STOPPED_SUCCESS")
        self.assertIn("enter", self.tracker.keys)
        self.assertIn("Stop verbalizing row 1 on column changes.", self.sim.messages)

    def test_case_3_not_active_application(self):
        notepad_edit = MockNVDAObject(name="Text Editor", role="editableText", appName="notepad", rootName="Untitled - Notepad")
        res = self.sim.run(notepad_edit, isManual=True)
        self.assertEqual(res, "NOT_SHEETS")
        self.assertEqual(len(self.tracker.keys), 0)
        self.assertIn("Not in a Google Sheets document.", self.sim.messages)

    def test_case_4_chrome_non_sheets_page(self):
        doc = MockNVDAObject(name="Google Search", role="document", value="https://www.google.com", appName="chrome", rootName="Google - Google Chrome")
        res = self.sim.run(doc, isManual=True)
        self.assertEqual(res, "NOT_SHEETS")
        self.assertEqual(len(self.tracker.keys), 0)
        self.assertIn("Not in a Google Sheets document.", self.sim.messages)

    def test_case_5_accessibility_menu_already_open(self):
        menuItem = MockNVDAObject(name="Verbalize to screen reader", role="menuitem", appName="chrome", rootName="Sheet1 - Google Sheets - Google Chrome")
        menuHierarchy = {
            'menu': ['Verbalize to screen reader'],
            'submenu': ['Stop verbalizing row 1']
        }
        res = self.sim.run(menuItem, menuHierarchy, isManual=True)
        self.assertEqual(res, "STOPPED_SUCCESS")
        # Should NOT have sent alt+shift+a because menu was already open
        self.assertNotIn("alt+shift+a", self.tracker.keys)
        self.assertIn("enter", self.tracker.keys)
        self.assertIn("Stop verbalizing row 1 on column changes.", self.sim.messages)

    def test_case_6_automatic_check_preserves_enabled_setting(self):
        doc = MockNVDAObject(name="Sales - Google Sheets", role="document", value="https://docs.google.com/spreadsheets/d/sales456/edit", rootName="Sales - Google Sheets - Google Chrome")
        cell = MockNVDAObject(name="C3", role="cell", parent=doc)

        menuHierarchy = {
            'menu': ['Verbalize to screen reader'],
            'submenu': ['Stop verbalizing row 1']
        }
        # In automatic mode (sheet load), it must NOT press Enter! It must preserve the setting!
        res = self.sim.run(cell, menuHierarchy, isManual=False)
        self.assertEqual(res, "ALREADY_ENABLED")
        self.assertNotIn("enter", self.tracker.keys)
        self.assertEqual(self.tracker.keys.count("escape"), 2)

    def test_case_7_menu_structure_changed(self):
        doc = MockNVDAObject(name="Sheet1 - Google Sheets", role="document", value="https://docs.google.com/spreadsheets/d/abc123/edit", rootName="Sheet1 - Google Sheets - Google Chrome")
        cell = MockNVDAObject(name="A1", role="cell", parent=doc)

        # Submenu no longer contains row 1 verbalization
        menuHierarchy = {
            'menu': ['Verbalize to screen reader'],
            'submenu': ['Speak selection', 'Show shortcut help']
        }
        res = self.sim.run(cell, menuHierarchy, isManual=True)
        self.assertEqual(res, "UNKNOWN_STATE")
        self.assertNotIn("enter", self.tracker.keys)
        self.assertEqual(self.tracker.keys.count("escape"), 2)
        self.assertIn("Google Sheets verbalization state could not be determined.", self.sim.messages)

    def test_case_8_and_9_multiple_tabs_tracked_independently(self):
        doc1 = MockNVDAObject(name="Tab1 - Google Sheets", role="document", value="https://docs.google.com/spreadsheets/d/doc1/edit", rootName="Tab1 - Google Sheets - Google Chrome")
        doc2 = MockNVDAObject(name="Tab2 - Google Sheets", role="document", value="https://docs.google.com/spreadsheets/d/doc2/edit", rootName="Tab2 - Google Sheets - Google Chrome")

        id1 = self.sim.getDocId(doc1)
        id2 = self.sim.getDocId(doc2)
        self.assertNotEqual(id1, id2)
        self.assertEqual(id1, "doc1")
        self.assertEqual(id2, "doc2")

        # Verify Tab 1
        menuHierarchy = {'menu': ['Verbalize to screen reader'], 'submenu': ['Verbalize row 1 on column changes']}
        self.sim.run(doc1, menuHierarchy)
        self.assertIn("doc1", self.sim.verifiedDocs)
        self.assertNotIn("doc2", self.sim.verifiedDocs)

        # Verify Tab 2
        self.sim.run(doc2, menuHierarchy)
        self.assertIn("doc1", self.sim.verifiedDocs)
        self.assertIn("doc2", self.sim.verifiedDocs)

    def test_case_focused_row_2_enabled(self):
        doc = MockNVDAObject(name="Sheet1 - Google Sheets", role="document", value="https://docs.google.com/spreadsheets/d/abc123/edit", rootName="Sheet1 - Google Sheets - Google Chrome")
        cell = MockNVDAObject(name="A2", role="cell", parent=doc)

        menuHierarchy = {
            'menu': ['Screen reader support', 'Braille support', 'Verbalize to screen reader'],
            'submenu': ['Verbalize row 2 on column changes w', 'Verbalize column A on row changes']
        }

        res = self.sim.run(cell, menuHierarchy, isManual=True)
        self.assertEqual(res, "ENABLED_SUCCESS")
        self.assertIn("enter", self.tracker.keys)
        self.assertIn("Verbalize row 2 on column changes enabled.", self.sim.messages)

    def test_case_focused_row_2_manual_stops(self):
        doc = MockNVDAObject(name="Sheet1 - Google Sheets", role="document", value="https://docs.google.com/spreadsheets/d/abc123/edit", rootName="Sheet1 - Google Sheets - Google Chrome")
        cell = MockNVDAObject(name="A2", role="cell", parent=doc)

        menuHierarchy = {
            'menu': ['Screen reader support', 'Braille support', 'Verbalize to screen reader'],
            'submenu': ['Stop verbalizing row 2 w', 'Verbalize column A on row changes']
        }

        res = self.sim.run(cell, menuHierarchy, isManual=True)
        self.assertEqual(res, "STOPPED_SUCCESS")
        self.assertIn("enter", self.tracker.keys)
        self.assertIn("Stop verbalizing row 2 on column changes.", self.sim.messages)

if __name__ == "__main__":
    unittest.main()
