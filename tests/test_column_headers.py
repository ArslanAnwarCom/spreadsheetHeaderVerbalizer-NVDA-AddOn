import json
import os
import tempfile
import unittest
from datetime import datetime
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from tests import addon_path  # noqa: F401  (makes globalPlugins importable)
import globalPlugins.spreadsheetHeaderVerbalizer as plugin
from globalPlugins.spreadsheetHeaderVerbalizer import verbalizer
from globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer import (
    ExcelCellInfo,
    ExcelRowVerbalizer,
    _colLetterToNumber,
    _colNumberToLetter,
)
from tests.test_excel_verbalizer import MockExcelCellObj, MockWorkbook, MockWorksheet

EXCEL_MESSAGE = "globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer.ui.message"
KEY = "C:\\Docs\\Budget.xlsx::Q1"


class TestExcelColumnHeaders(unittest.TestCase):
    def setUp(self):
        tmpDir = tempfile.TemporaryDirectory()
        self.addCleanup(tmpDir.cleanup)
        self.cfgPath = os.path.join(tmpDir.name, "rules.json")
        self.ws = MockWorksheet(
            name="Q1",
            workbook=MockWorkbook("Budget.xlsx"),
            grid={(1, 1): "Item", (1, 2): "January", (1, 3): "February", (2, 1): "Rent", (3, 1): "Food"},
        )
        self.v = ExcelRowVerbalizer(configPath=self.cfgPath)

    def cell(self, row, col):
        return MockExcelCellObj(rowNumber=row, columnNumber=col, worksheet=self.ws)

    def spoken(self, func, *cells):
        with patch(EXCEL_MESSAGE) as message:
            for cell in cells:
                func(self.cell(*cell))
        return [call.args[0] for call in message.call_args_list]

    def test_column_letters(self):
        for number in (1, 26, 27, 52, 703, 16384):
            self.assertEqual(_colLetterToNumber(_colNumberToLetter(number)), number)
        self.assertEqual(_colNumberToLetter(16384), "XFD")

    def test_toggle_and_persistence(self):
        self.assertEqual(
            self.spoken(self.v.toggleColumnVerbalization, (2, 1)),
            ["Verbalize column A on row changes enabled."],
        )
        reloaded = ExcelRowVerbalizer(configPath=self.cfgPath)
        self.assertEqual(reloaded.getHeaderColumn(KEY), 1)
        self.assertIsNone(reloaded.getHeaderRow(KEY))
        # Stopping works from any column and names the column that was on.
        self.assertEqual(
            self.spoken(reloaded.toggleColumnVerbalization, (2, 3)),
            ["Stop verbalizing column A on row changes."],
        )
        self.assertFalse(ExcelRowVerbalizer(configPath=self.cfgPath).hasAnyRules())

    def test_announces_only_on_row_change(self):
        self.spoken(self.v.toggleColumnVerbalization, (2, 1))
        self.assertEqual(self.spoken(self.v.handleGainFocus, (2, 2), (2, 3)), [])
        self.assertEqual(self.spoken(self.v.handleGainFocus, (3, 3)), ["Food"])
        # On the header column itself the header is not repeated.
        self.assertEqual(self.spoken(self.v.handleGainFocus, (3, 1), (2, 1)), [])

    def test_row_and_column_headers_together(self):
        self.spoken(self.v.toggleRowVerbalization, (1, 1))
        self.spoken(self.v.toggleColumnVerbalization, (1, 1))
        self.assertEqual(self.spoken(self.v.handleGainFocus, (2, 2)), ["January", "Rent"])
        self.assertEqual(self.spoken(self.v.handleGainFocus, (2, 3)), ["February"])
        self.assertEqual(self.spoken(self.v.handleGainFocus, (3, 3)), ["Food"])
        # Turning one off keeps the other.
        self.spoken(self.v.toggleRowVerbalization, (3, 3))
        self.assertEqual(ExcelRowVerbalizer(configPath=self.cfgPath).getHeaderColumn(KEY), 1)

    def test_reads_settings_of_earlier_versions(self):
        with open(self.cfgPath, "w", encoding="utf-8") as f:
            json.dump({KEY: 4}, f)
        v = ExcelRowVerbalizer(configPath=self.cfgPath)
        self.assertEqual(v.getHeaderRow(KEY), 4)
        self.assertIsNone(v.getHeaderColumn(KEY))


class TestExcelNarrowColumns(unittest.TestCase):
    """Excel displays "########" when a date or number doesn't fit in its column."""

    DATE_FORMAT = "[$-F800]dddd, mmmm dd, yyyy"

    def headerText(self, text, value2, value=None, formatted=None):
        cell = SimpleNamespace(
            Text=text, Value2=value2, Value=lambda: value, NumberFormatLocal=self.DATE_FORMAT
        )
        ws = MagicMock()
        ws.Cells.return_value = cell
        formatter = ws.Application.WorksheetFunction.Text
        if formatted is None:
            formatter.side_effect = OSError("call failed")
        else:
            formatter.return_value = formatted
        info = ExcelCellInfo(sheetKey=KEY, row=3, col=8, worksheetObj=ws)
        with tempfile.TemporaryDirectory() as folder:
            v = ExcelRowVerbalizer(configPath=os.path.join(folder, "rules.json"))
            return v.getHeaderCellText(None, info, 2), formatter

    def test_date_is_formatted_by_excel(self):
        text, formatter = self.headerText("########", 45980.0, formatted="Wednesday, November 19, 2025")
        self.assertEqual(text, "Wednesday, November 19, 2025")
        formatter.assert_called_once_with(45980.0, self.DATE_FORMAT)

    def test_date_fallback(self):
        text, _formatter = self.headerText("########", 45980.0, value=datetime(2025, 11, 19))
        self.assertEqual(text, "Wednesday, November 19, 2025")

    def test_other_text_is_unchanged(self):
        for displayed in ("Monday, November 17, 2025", "# of classes", "##"):
            text, formatter = self.headerText(displayed, displayed)
            self.assertEqual(text, displayed)
            formatter.assert_not_called()


class FakeSheetsMenu:
    """Google Sheets' submenu, with the item names recorded from the real one."""

    def __init__(self, rowItem, columnItem):
        self.role = SimpleNamespace(MENUITEM=1, POPUPMENU=2, MENU=3, CELL=4)
        app = SimpleNamespace(appName="chrome")
        names = [
            "Verbalize formatting f", "Always verbalize options v \u25ba",
            "Verbalize row r Ctrl+Alt+Shift+R", "Verbalize column l Ctrl+Alt+Shift+C", "",
            rowItem, columnItem, "", "Start monitoring A2 m",
            "Verbalize comment anchor a Ctrl+Alt+A Ctrl+Alt+A",
        ]
        self.menu = SimpleNamespace(role=self.role.MENU, name="", parent=None, appModule=app)
        self.menu.children = [
            SimpleNamespace(name=n, role=self.role.MENUITEM, parent=self.menu, appModule=app, children=[])
            for n in names
        ]
        self.cell = SimpleNamespace(name="A2", role=self.role.CELL, parent=None, appModule=app, children=[])
        self.focus = self.menu.children[0]
        self.keys = []
        self.activated = None

    def sendKey(self, key):
        self.keys.append(key)
        items = self.menu.children
        if key == "enter":
            self.activated = self.focus.name
            self.focus = self.cell
        elif key == "downArrow":
            self.focus = items[(items.index(self.focus) + 1) % len(items)]
        elif len(key) == 1:
            for item in items:
                if f" {key}" in item.name.replace(" \u25ba", "").split(" Ctrl")[0][-2:]:
                    self.activated = item.name
                    self.focus = self.cell
        return True


class TestGoogleSheetsColumn(unittest.TestCase):
    def activate(self, axis, rowItem, columnItem):
        menu = FakeSheetsMenu(rowItem, columnItem)
        api = MagicMock()
        api.getFocusObject = lambda: menu.focus
        core = MagicMock()
        core.callLater = lambda ms, func, *args: func(*args)
        ui = MagicMock()
        with patch.multiple(
            verbalizer, api=api, core=core, ui=ui, sendKey=menu.sendKey,
            controlTypes=SimpleNamespace(Role=menu.role),
        ):
            verbalizer.VerbalizationChecker(MagicMock(), isManual=True, axis=axis)._stepInspectSubmenu()
        return menu, [call.args[0] for call in ui.message.call_args_list]

    def test_start_column(self):
        menu, messages = self.activate(
            verbalizer.ColumnAxis, "Stop verbalizing row 1 w", "Verbalize column B on row changes u"
        )
        self.assertEqual(menu.activated, "Verbalize column B on row changes u")
        self.assertEqual(menu.keys, ["u"])
        self.assertEqual(messages, ["Verbalize column B on row changes enabled."])

    def test_stop_column(self):
        menu, messages = self.activate(
            verbalizer.ColumnAxis, "Verbalize row 2 on column changes w", "Stop verbalizing column A u"
        )
        self.assertEqual(menu.activated, "Stop verbalizing column A u")
        self.assertEqual(messages, ["Stop verbalizing column A on row changes."])

    def test_column_letter_is_not_taken_for_an_accelerator(self):
        # "a" would open the comment anchor command.
        menu, _messages = self.activate(
            verbalizer.ColumnAxis, "Verbalize row 2 on column changes w", "Stop verbalizing column A"
        )
        self.assertEqual(menu.activated, "Stop verbalizing column A")
        self.assertNotIn("a", menu.keys)

    def test_row_is_unaffected_by_column_setting(self):
        menu, messages = self.activate(
            verbalizer.RowAxis, "Verbalize row 2 on column changes w", "Stop verbalizing column A u"
        )
        self.assertEqual(menu.activated, "Verbalize row 2 on column changes w")
        self.assertEqual(messages, ["Verbalize row 2 on column changes enabled."])


class TestShortcutConflict(unittest.TestCase):
    """Another add-on, such as Typing SFX, can use NVDA+Shift+C as well."""

    def resolve(self, appName, title="", otherIsPlugin=True, userMap=()):
        class Base:
            def getScript(self, gesture):
                return self.script_enableColumnVerbalization

        class Other(Base if otherIsPlugin else object):
            def script_other(self, gesture):
                pass

        class Own(plugin.GlobalPlugin, Base):
            def __init__(self):
                pass

        own = Own()
        otherScript = Other().script_other
        gesture = SimpleNamespace(script=otherScript)
        focus = SimpleNamespace(appModule=SimpleNamespace(appName=appName))
        api = SimpleNamespace(getFocusObject=lambda: focus, getForegroundObject=lambda: None)
        with patch.object(plugin, "api", api), \
            patch.object(verbalizer, "api", api), \
            patch.object(plugin, "isGoogleSheetsWindow", lambda: "Google Sheets" in title), \
            patch.object(plugin, "globalPluginHandler", SimpleNamespace(GlobalPlugin=Base)), \
            patch.object(plugin, "scriptHandler", SimpleNamespace(getGlobalMapScripts=lambda g: list(userMap))):
            self.assertTrue(own._resolveShortcutConflict(gesture=gesture))
        return "own" if gesture.script == own.script_enableColumnVerbalization else "other"

    def test_wins_in_spreadsheets_only(self):
        self.assertEqual(self.resolve("excel"), "own")
        self.assertEqual(self.resolve("chrome", "Sales - Google Sheets - Google Chrome"), "own")
        self.assertEqual(self.resolve("chrome", "News - Google Chrome"), "other")
        self.assertEqual(self.resolve("notepad"), "other")

    def test_respects_input_gestures_changes(self):
        self.assertEqual(self.resolve("excel", userMap=[("cls", "script")]), "other")


if __name__ == "__main__":
    unittest.main()
