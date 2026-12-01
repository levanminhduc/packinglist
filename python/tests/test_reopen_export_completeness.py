import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.box.box_column_scanner import scan_box_columns, scan_size_columns
from tests.fakes import FakeSizeFilterConfig, FakeWorksheet

SIZES_COT_F = [
    "044", "046", "048", "050", "052", "054", "056", "058", "060", "062",
    "064", "088", "092", "096", "100", "104", "108", "112", "116", "120",
    "124", "146", "148", "150", "152", "154", "156", "158", "162", "252",
    "254", "256", "260",
]

DU_LIEU_THAT = [
    ("044", 7, 1, 2, 20), ("046", 8, 3, 4, 20), ("048", 9, 5, 17, 130),
    ("050", 10, 18, 23, 60), ("052", 11, 24, 43, 200), ("054", 12, 44, 60, 170),
    ("056", 13, 61, 69, 90), ("058", 14, 70, 75, 60), ("060", 15, 76, 79, 40),
    ("062", 16, 80, 81, 20), ("092", 17, 82, 82, 10), ("096", 18, 83, 84, 20),
    ("100", 19, 85, 85, 10), ("104", 20, 86, 86, 10), ("112", 21, 87, 88, 20),
    ("116", 22, 89, 90, 20), ("146", 23, 91, 91, 10), ("148", 24, 92, 94, 30),
    ("150", 25, 95, 98, 40), ("152", 26, 99, 101, 30), ("154", 27, 102, 103, 20),
    ("156", 28, 104, 104, 10), ("158", 29, 105, 105, 10), ("254", 30, 106, 106, 10),
    ("256", 31, 107, 107, 10), ("260", 32, 108, 108, 10),
]


def dung_sheet_9013501() -> FakeWorksheet:
    cells = {}

    for offset, size in enumerate(SIZES_COT_F):
        row = 19 + offset
        cells[(row, 1)] = 9013501
        cells[(row, 6)] = size

    size_to_row = {size: 19 + i for i, size in enumerate(SIZES_COT_F)}

    for size, column, box_start, box_end, pcs in DU_LIEU_THAT:
        cells[(15, column)] = box_start
        cells[(16, column)] = box_end
        cells[(18, column)] = box_end - box_start + 1
        cells[(size_to_row[size], column)] = pcs

    cells[(15, 33)] = 109
    cells[(16, 33)] = 108
    cells[(18, 33)] = 0
    cells[(15, 34)] = 109
    cells[(16, 34)] = 108
    cells[(18, 34)] = 0

    cells[(15, 35)] = "Tot QTY"
    cells[(18, 35)] = 108
    cells[(16, 36)] = " (KG)"
    cells[(16, 37)] = " (KG)"

    for size, _, _, _, pcs in DU_LIEU_THAT:
        cells[(size_to_row[size], 35)] = pcs
    cells[(size_to_row["254"], 37)] = 11.8

    return FakeWorksheet(cells, used_last_column=37)


def make_manager():
    from excel_automation.box.box_list_export_config import BoxListExportConfig
    from excel_automation.box.box_list_export_manager import BoxListExportManager

    return BoxListExportManager(
        BoxListExportConfig(),
        FakeSizeFilterConfig(column="F", start_row=19, end_row=59)
    )


class TestMoLaiSheetDaXuLy(unittest.TestCase):

    def setUp(self):
        self.worksheet = dung_sheet_9013501()

    def test_scan_tim_du_26_size_co_du_lieu(self):
        box_columns = scan_box_columns(self.worksheet, start_col=7, end_col=37)
        layouts = scan_size_columns(self.worksheet, "F", 19, 51, box_columns)

        self.assertEqual(len(layouts), 26)

        for size in ["092", "096", "100", "104", "112", "116", "146", "148",
                     "150", "152", "154", "156", "158", "256", "260"]:
            self.assertIn(size, layouts, f"Size {size} bị bỏ sót")

    def test_scan_khong_tick_size_trong(self):
        box_columns = scan_box_columns(self.worksheet, start_col=7, end_col=37)
        layouts = scan_size_columns(self.worksheet, "F", 19, 51, box_columns)

        for size in ["064", "088", "108", "120", "124", "162", "252"]:
            self.assertNotIn(size, layouts, f"Size {size} không có dữ liệu mà vẫn được tick")

    def test_scan_doc_dung_so_pcs(self):
        box_columns = scan_box_columns(self.worksheet, start_col=7, end_col=37)
        layouts = scan_size_columns(self.worksheet, "F", 19, 51, box_columns)

        self.assertEqual(layouts["044"].total_pcs, 20)
        self.assertEqual(layouts["048"].total_pcs, 130)
        self.assertEqual(layouts["254"].total_pcs, 10)
        self.assertEqual(layouts["260"].total_pcs, 10)

    def test_xuat_du_108_thung(self):
        box_columns = scan_box_columns(self.worksheet, start_col=7, end_col=37)
        layouts = scan_size_columns(self.worksheet, "F", 19, 51, box_columns)
        selected_sizes = sorted(layouts.keys())

        manager = make_manager()
        box_ranges_dict = manager.step_read_box_ranges(self.worksheet, selected_sizes)
        result = manager.step_analyze_and_build_result(
            self.worksheet, self.worksheet, selected_sizes, box_ranges_dict, 10
        )

        self.assertTrue(result.success, result.error_message)
        self.assertEqual(result.total_boxes, 108)

        so_thung = set()
        for box_range in result.box_ranges:
            so_thung.update(box_range.get_box_numbers())
        self.assertEqual(so_thung, set(range(1, 109)))

    def test_luat_cu_6_cong_position_bi_thieu_thung(self):
        selected_sizes = []
        for offset, size in enumerate(SIZES_COT_F):
            row = 19 + offset
            column = 7 + offset
            if self.worksheet.cells.get((row, column)) is not None:
                selected_sizes.append(size)

        self.assertEqual(len(selected_sizes), 11)

        manager = make_manager()
        box_ranges_dict = manager.step_read_box_ranges(self.worksheet, selected_sizes)
        result = manager.step_analyze_and_build_result(
            self.worksheet, self.worksheet, selected_sizes, box_ranges_dict, 10
        )

        self.assertEqual(result.total_boxes, 82)


if __name__ == '__main__':
    unittest.main()
