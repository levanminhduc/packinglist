import re
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))


def col_letter_to_number(letter: str) -> int:
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result


class FakeCell:
    def __init__(self, row: int, column: int):
        self.Row = row
        self.Column = column


class FakeRange:
    def __init__(self, value):
        self.Value = value


class FakeWorksheet:
    RANGE_PATTERN = re.compile(r'^([A-Z]+)(\d+):([A-Z]+)(\d+)$')

    def __init__(self, cells, used_last_column: int = 38):
        self.cells = cells
        self.Name = "GOC"
        self.UsedRange = SimpleNamespace(
            Column=1,
            Columns=SimpleNamespace(Count=used_last_column)
        )

    def Cells(self, row: int, column: int) -> FakeCell:
        return FakeCell(row, column)

    def Range(self, first, second=None) -> FakeRange:
        if second is None:
            match = self.RANGE_PATTERN.match(str(first).upper())
            if not match:
                raise ValueError(f"Range khong hop le: {first}")
            start_col = col_letter_to_number(match.group(1))
            start_row = int(match.group(2))
            end_col = col_letter_to_number(match.group(3))
            end_row = int(match.group(4))
        else:
            start_row, start_col = first.Row, first.Column
            end_row, end_col = second.Row, second.Column

        if start_row == end_row and start_col == end_col:
            return FakeRange(self.cells.get((start_row, start_col)))

        values = tuple(
            tuple(self.cells.get((row, col)) for col in range(start_col, end_col + 1))
            for row in range(start_row, end_row + 1)
        )
        return FakeRange(values)


class FakeSizeFilterConfig:
    def __init__(self, column: str = "F", start_row: int = 19, end_row: int = 59):
        self._column = column
        self._start_row = start_row
        self._end_row = end_row

    def get_column(self) -> str:
        return self._column

    def get_start_row(self) -> int:
        return self._start_row

    def get_end_row(self) -> int:
        return self._end_row


def make_manager(size_filter_config):
    from excel_automation.box_list_export_config import BoxListExportConfig
    from excel_automation.box_list_export_manager import BoxListExportManager

    return BoxListExportManager(BoxListExportConfig(), size_filter_config)


def fill_column_a(cells, start_row: int, end_row: int):
    for row in range(start_row, end_row + 1):
        cells[(row, 1)] = f"r{row}"


class TestReadBoxRangesUsesSizeFilterConfig(unittest.TestCase):

    def test_uses_size_column_from_size_filter_config(self):
        cells = {}
        fill_column_a(cells, 21, 22)

        cells[(21, 5)] = 38.0
        cells[(22, 5)] = 40.0

        cells[(15, 6)] = 1
        cells[(16, 6)] = 4
        cells[(15, 7)] = 5
        cells[(16, 7)] = 9

        cells[(21, 6)] = 10
        cells[(22, 7)] = 12

        worksheet = FakeWorksheet(cells)
        manager = make_manager(FakeSizeFilterConfig(column="E", start_row=21, end_row=30))

        result = manager.read_box_ranges(worksheet, ["038", "040"])

        self.assertEqual(result["038"], [(1, 4, 6, 10)])
        self.assertEqual(result["040"], [(5, 9, 7, 12)])

    def test_finds_size_below_configured_end_row(self):
        cells = {}
        fill_column_a(cells, 19, 62)

        cells[(62, 6)] = 46.0

        cells[(15, 7)] = 1
        cells[(16, 7)] = 3
        cells[(62, 7)] = 5

        worksheet = FakeWorksheet(cells)
        manager = make_manager(FakeSizeFilterConfig(column="F", start_row=19, end_row=59))

        result = manager.read_box_ranges(worksheet, ["046"])

        self.assertEqual(result["046"], [(1, 3, 7, 5)])


class TestEmptyResultDiagnostics(unittest.TestCase):

    def _analyze(self, manager, worksheet, selected_sizes):
        box_ranges_dict = manager.read_box_ranges(worksheet, selected_sizes)
        return manager.step_analyze_and_build_result(
            SimpleNamespace(), worksheet, selected_sizes, box_ranges_dict
        )

    def test_reports_size_column_mismatch(self):
        cells = {}
        fill_column_a(cells, 19, 25)

        cells[(15, 7)] = 1
        cells[(16, 7)] = 3

        worksheet = FakeWorksheet(cells)
        manager = make_manager(FakeSizeFilterConfig(column="F", start_row=19, end_row=59))

        result = self._analyze(manager, worksheet, ["038"])

        self.assertFalse(result.success)
        self.assertIn("cột F", result.error_message)
        self.assertIn("19", result.error_message)

    def test_reports_missing_box_rows(self):
        cells = {}
        fill_column_a(cells, 19, 25)

        cells[(19, 6)] = 38.0
        cells[(19, 7)] = 10

        worksheet = FakeWorksheet(cells)
        manager = make_manager(FakeSizeFilterConfig(column="F", start_row=19, end_row=59))

        result = self._analyze(manager, worksheet, ["038"])

        self.assertFalse(result.success)
        self.assertIn("15", result.error_message)
        self.assertIn("16", result.error_message)

    def test_reports_missing_quantities(self):
        cells = {}
        fill_column_a(cells, 19, 25)

        cells[(19, 6)] = 38.0
        cells[(15, 7)] = 1
        cells[(16, 7)] = 3

        worksheet = FakeWorksheet(cells)
        manager = make_manager(FakeSizeFilterConfig(column="F", start_row=19, end_row=59))

        result = self._analyze(manager, worksheet, ["038"])

        self.assertFalse(result.success)
        self.assertIn("số lượng", result.error_message)

    def test_diagnostics_recorded_after_read(self):
        cells = {}
        fill_column_a(cells, 19, 25)

        cells[(19, 6)] = 38.0
        cells[(15, 7)] = 1
        cells[(16, 7)] = 3
        cells[(19, 7)] = 10

        worksheet = FakeWorksheet(cells)
        manager = make_manager(FakeSizeFilterConfig(column="F", start_row=19, end_row=59))

        manager.read_box_ranges(worksheet, ["038"])
        diagnostics = manager.last_diagnostics

        self.assertEqual(diagnostics["size_column"], "F")
        self.assertEqual(diagnostics["size_start_row"], 19)
        self.assertEqual(diagnostics["sizes_matched"], 1)
        self.assertEqual(diagnostics["box_columns"], 1)


if __name__ == '__main__':
    unittest.main()
