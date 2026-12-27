import os
import tempfile
import unittest
from unittest.mock import patch

from tests import addon_path  # noqa: F401  (makes globalPlugins importable)
from globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer import (
    ExcelRowVerbalizer,
    _colLetterToNumber,
    isExcel,
    isExcelCell,
)


class MockAppModule:
    def __init__(self, appName):
        self.appName = appName


class MockWorkbook:
    def __init__(self, name="Sales.xlsx"):
        self.Name = name
        self.FullName = f"C:\\Docs\\{name}"


class MockCellValue:
    def __init__(self, text="", value=None):
        self.Text = text
        self.Value = value


class MockWorksheet:
    def __init__(self, name="Sheet1", workbook=None, grid=None):
        self.Name = name
        self.Parent = workbook or MockWorkbook()
        self._grid = grid or {}

    def Cells(self, row, col):
        return MockCellValue(text=self._grid.get((row, col), ""))


class MockExcelCellObj:
    def __init__(
        self,
        appName="excel",
        rowNumber=None,
        columnNumber=None,
        cellCoordsText="",
        name="",
        windowClassName="EXCEL7",
        worksheet=None,
        role=None,
    ):
        self.appModule = MockAppModule(appName) if appName else None
        self.rowNumber = rowNumber
        self.columnNumber = columnNumber
        self.cellCoordsText = cellCoordsText
        self.name = name
        self.windowClassName = windowClassName
        self.excelWorksheetObject = worksheet
        self.role = role
        self.parent = None
        self.rootNVDAObject = None


class TestExcelVerbalizer(unittest.TestCase):
    def setUp(self):
        self.tmpDir = tempfile.TemporaryDirectory()
        self.cfgPath = os.path.join(self.tmpDir.name, "excel_rules.json")
        self.ws = MockWorksheet(
            name="Q1",
            workbook=MockWorkbook("Budget.xlsx"),
            grid={
                (1, 1): "Item",
                (1, 2): "January",
                (1, 3): "February",
                (4, 2): "Jan Total",
                (4, 3): "Feb Total",
            },
        )

    def tearDown(self):
        self.tmpDir.cleanup()

    def test_col_letter_to_number(self):
        self.assertEqual(_colLetterToNumber("A"), 1)
        self.assertEqual(_colLetterToNumber("Z"), 26)
        self.assertEqual(_colLetterToNumber("AA"), 27)
        self.assertIsNone(_colLetterToNumber(""))

    def test_is_excel_and_cell_detection(self):
        cell = MockExcelCellObj(rowNumber=2, columnNumber=2, worksheet=self.ws)
        self.assertTrue(isExcel(cell))
        self.assertTrue(isExcelCell(cell))

        editCell = MockExcelCellObj(
            rowNumber=2, columnNumber=2, windowClassName="EXCEL6", worksheet=self.ws
        )
        self.assertTrue(isExcel(editCell))
        self.assertFalse(isExcelCell(editCell))

        chromeObj = MockExcelCellObj(appName="chrome", rowNumber=2, columnNumber=2)
        self.assertFalse(isExcel(chromeObj))
        self.assertFalse(isExcelCell(chromeObj))

    def test_coord_fallback_without_row_col_attrs(self):
        cell = MockExcelCellObj(cellCoordsText="C5", worksheet=self.ws)
        v = ExcelRowVerbalizer(configPath=self.cfgPath)
        info = v.getCellInfo(cell)
        self.assertIsNotNone(info)
        self.assertEqual(info.row, 5)
        self.assertEqual(info.col, 3)
        self.assertEqual(info.sheetKey, "C:\\Docs\\Budget.xlsx::Q1")

    def test_coord_takes_precedence_over_offset_uia_row_number(self):
        # In Excel UIA mode, rowNumber can be 2 on Row 1 because row 0 is the A/B/C header.
        cell = MockExcelCellObj(
            rowNumber=2, columnNumber=2, cellCoordsText="B1", worksheet=self.ws
        )
        v = ExcelRowVerbalizer(configPath=self.cfgPath)
        info = v.getCellInfo(cell)
        self.assertIsNotNone(info)
        self.assertEqual(info.row, 1)
        self.assertEqual(info.col, 2)

    def test_toggle_and_persistence(self):
        v = ExcelRowVerbalizer(configPath=self.cfgPath)
        cellB4 = MockExcelCellObj(rowNumber=4, columnNumber=2, worksheet=self.ws)

        with patch("globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer.ui.message") as mockMsg:
            enabled = v.toggleRowVerbalization(cellB4)
            self.assertTrue(enabled)
            mockMsg.assert_called_with("Verbalize row 4 on column changes enabled.")

        # Reload from disk in a fresh instance
        v2 = ExcelRowVerbalizer(configPath=self.cfgPath)
        self.assertEqual(v2.getHeaderRow("C:\\Docs\\Budget.xlsx::Q1"), 4)

        with patch("globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer.ui.message") as mockMsg:
            enabled2 = v2.toggleRowVerbalization(cellB4)
            self.assertFalse(enabled2)
            mockMsg.assert_called_with("Stop verbalizing row 4 on column changes.")

        v3 = ExcelRowVerbalizer(configPath=self.cfgPath)
        self.assertIsNone(v3.getHeaderRow("C:\\Docs\\Budget.xlsx::Q1"))

    def test_empty_cell_with_named_property_does_not_speak_repr(self):
        class NamedProperty:
            pass

        class EmptyCellWorksheet(MockWorksheet):
            def Cells(self, row, col):
                return MockCellValue(text="", value=NamedProperty())

        ws = EmptyCellWorksheet(name="Q1", workbook=MockWorkbook("Budget.xlsx"))
        v = ExcelRowVerbalizer(configPath=self.cfgPath)
        cellD1 = MockExcelCellObj(rowNumber=1, columnNumber=4, worksheet=ws)
        cellD2 = MockExcelCellObj(rowNumber=2, columnNumber=4, worksheet=ws)

        with patch("globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer.ui.message"):
            v.toggleRowVerbalization(cellD1)

        with patch("globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer.ui.message") as mockMsg:
            v._lastPos = ("C:\\Docs\\Budget.xlsx::Q1", 1)
            v.handleGainFocus(cellD2)
            mockMsg.assert_not_called()

    def test_announce_only_on_column_change(self):
        v = ExcelRowVerbalizer(configPath=self.cfgPath)
        cellB1 = MockExcelCellObj(rowNumber=1, columnNumber=2, worksheet=self.ws)
        cellB2 = MockExcelCellObj(rowNumber=2, columnNumber=2, worksheet=self.ws)
        cellB3 = MockExcelCellObj(rowNumber=3, columnNumber=2, worksheet=self.ws)
        cellC3 = MockExcelCellObj(rowNumber=3, columnNumber=3, worksheet=self.ws)
        cellC1 = MockExcelCellObj(rowNumber=1, columnNumber=3, worksheet=self.ws)

        with patch("globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer.ui.message"):
            v.toggleRowVerbalization(cellB1)

        with patch("globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer.ui.message") as mockMsg:
            # Moving down in same column (B1 -> B2 -> B3): should NOT announce header
            v.handleGainFocus(cellB2)
            v.handleGainFocus(cellB3)
            mockMsg.assert_not_called()

            # Moving right to column C (B3 -> C3): SHOULD announce "February"
            v.handleGainFocus(cellC3)
            mockMsg.assert_called_once_with("February")

        with patch("globalPlugins.spreadsheetHeaderVerbalizer.excel_verbalizer.ui.message") as mockMsg:
            # Moving onto header row itself in a new column (C3 -> B1): should NOT repeat header
            v._lastPos = ("C:\\Docs\\Budget.xlsx::Q1", 3)
            v.handleGainFocus(cellB1)
            mockMsg.assert_not_called()


if __name__ == "__main__":
    unittest.main()
