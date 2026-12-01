import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.size_service import load_size_layout
from excel_automation.box.box_column_scanner import SizeLayout


class StubScanner:

    def __init__(self, box_columns=None, box_scan_ok=True,
                 layouts=None, size_scan_ok=True):
        self.box_columns = box_columns if box_columns is not None else {7: (1, 5)}
        self.box_scan_ok = box_scan_ok
        self.layouts = layouts if layouts is not None else {}
        self.size_scan_ok = size_scan_ok
        self.box_args = None
        self.size_args = None

    def scan_box(self, worksheet, start_col, end_col):
        self.box_args = (start_col, end_col)
        return self.box_columns, self.box_scan_ok

    def scan_sizes(self, worksheet, column, start_row, end_row, box_columns):
        self.size_args = (column, start_row, end_row, box_columns)
        return self.layouts, self.size_scan_ok


def fake_worksheet(used_first_column=1, used_column_count=38, broken=False):
    if broken:
        return SimpleNamespace()
    last_column = used_first_column + used_column_count - 1

    def cells(row, column):
        return SimpleNamespace(End=lambda direction: SimpleNamespace(Column=last_column))

    return SimpleNamespace(
        UsedRange=SimpleNamespace(
            Column=used_first_column,
            Columns=SimpleNamespace(Count=used_column_count),
        ),
        Columns=SimpleNamespace(Count=16384),
        Cells=cells,
    )


def run_load(scanner, available_sizes=("038", "040"), worksheet=None,
             column="F", start_row=19, end_row=59):
    return load_size_layout(
        worksheet=worksheet if worksheet is not None else fake_worksheet(),
        column=column,
        start_row=start_row,
        end_row=end_row,
        available_sizes=list(available_sizes),
        scan_box_columns=scanner.scan_box,
        scan_size_columns=scanner.scan_sizes,
    )


class TestUnreadableSheet(unittest.TestCase):

    def test_an_unreadable_box_range_marks_the_layout_unknown(self):
        result = run_load(StubScanner(box_scan_ok=False))

        self.assertFalse(result["scan_ok"])
        self.assertEqual(
            result["status"],
            "Không đọc được dải thùng từ Excel - hãy bấm 🔄 Refresh Số Liệu",
        )
        self.assertEqual(result["column_map"], {})

    def test_an_unreadable_box_range_stops_before_scanning_sizes(self):
        scanner = StubScanner(box_scan_ok=False)

        run_load(scanner)

        self.assertIsNone(scanner.size_args)

    def test_unreadable_size_data_marks_the_layout_unknown(self):
        result = run_load(StubScanner(size_scan_ok=False))

        self.assertFalse(result["scan_ok"])
        self.assertEqual(
            result["status"],
            "Không đọc được số liệu size từ Excel - hãy bấm 🔄 Refresh Số Liệu",
        )

    def test_a_sheet_that_cannot_be_measured_is_reported_not_guessed(self):
        def explode(*args, **kwargs):
            raise OSError("COM gãy")

        result = load_size_layout(
            worksheet=fake_worksheet(),
            column="F",
            start_row=19,
            end_row=59,
            available_sizes=["038"],
            scan_box_columns=explode,
            scan_size_columns=explode,
        )

        self.assertFalse(result["scan_ok"])
        self.assertEqual(result["status"], "Lỗi khi đọc số liệu từ Excel")


class TestSheetWithoutBoxes(unittest.TestCase):

    def test_a_sheet_with_no_box_columns_is_readable_but_empty(self):
        result = run_load(StubScanner(box_columns={}))

        self.assertTrue(result["scan_ok"])
        self.assertEqual(result["column_map"], {})
        self.assertEqual(result["status"], "Đã quét 2 sizes - Chưa có dải thùng")

    def test_a_sheet_with_boxes_but_no_quantities_says_so(self):
        result = run_load(StubScanner(layouts={}))

        self.assertTrue(result["scan_ok"])
        self.assertEqual(result["status"], "Đã quét 2 sizes - Chưa có số liệu")


class TestLoadedLayout(unittest.TestCase):

    def test_reports_the_columns_and_quantities_it_found(self):
        scanner = StubScanner(layouts={
            "038": SizeLayout(size="038", row=19, total_pcs=45, columns=[7]),
            "040": SizeLayout(size="040", row=20, total_pcs=35, columns=[8, 9]),
        })

        result = run_load(scanner)

        self.assertEqual(result["column_map"], {"038": [7], "040": [8, 9]})
        self.assertEqual(result["quantities"], {"038": 45, "040": 35})

    def test_ignores_sizes_the_sheet_no_longer_shows(self):
        scanner = StubScanner(layouts={
            "038": SizeLayout(size="038", row=19, total_pcs=45, columns=[7]),
            "099": SizeLayout(size="099", row=25, total_pcs=10, columns=[8]),
        })

        result = run_load(scanner, available_sizes=("038", "040"))

        self.assertEqual(list(result["column_map"]), ["038"])

    def test_names_the_sizes_spread_over_several_columns(self):
        scanner = StubScanner(layouts={
            "038": SizeLayout(size="038", row=19, total_pcs=45, columns=[7]),
            "040": SizeLayout(size="040", row=20, total_pcs=35, columns=[8, 9]),
        })

        result = run_load(scanner)

        self.assertEqual(result["multi_column_sizes"], ["040"])
        self.assertEqual(
            result["status"],
            "Đã load 2 size từ Excel - 1 size trải nhiều cột (040), "
            "sửa trực tiếp trong Excel",
        )

    def test_says_nothing_about_spreading_when_every_size_has_one_column(self):
        scanner = StubScanner(layouts={
            "038": SizeLayout(size="038", row=19, total_pcs=45, columns=[7]),
        })

        result = run_load(scanner)

        self.assertEqual(result["status"], "Đã load 1 size từ Excel")


class TestScanWindow(unittest.TestCase):

    def test_starts_scanning_boxes_one_column_after_the_size_column(self):
        scanner = StubScanner()

        run_load(scanner, column="F")

        self.assertEqual(scanner.box_args[0], 7)

    def test_stretches_the_scan_to_the_last_used_column(self):
        scanner = StubScanner()

        run_load(scanner, worksheet=fake_worksheet(used_first_column=1, used_column_count=42))

        self.assertEqual(scanner.box_args[1], 42)

    def test_falls_back_to_thirty_eight_columns_when_the_sheet_will_not_say(self):
        scanner = StubScanner()

        run_load(scanner, worksheet=fake_worksheet(broken=True))

        self.assertEqual(scanner.box_args[1], 38)

    def test_never_scans_backwards_on_a_narrow_sheet(self):
        scanner = StubScanner()

        run_load(scanner, worksheet=fake_worksheet(used_first_column=1, used_column_count=3))

        self.assertEqual(scanner.box_args, (7, 7))


if __name__ == "__main__":
    unittest.main()
