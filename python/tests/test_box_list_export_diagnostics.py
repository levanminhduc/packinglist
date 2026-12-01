import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from tests.fakes import (
    FakeSizeFilterConfig,
    FakeWorksheet,
    col_letter_to_number,
    fill_column_a,
)


def make_manager(size_filter_config):
    from excel_automation.box.box_list_export_config import BoxListExportConfig
    from excel_automation.box.box_list_export_manager import BoxListExportManager

    return BoxListExportManager(BoxListExportConfig(), size_filter_config)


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
