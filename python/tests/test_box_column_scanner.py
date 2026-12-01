import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.box.box_column_scanner import (
    build_box_columns,
    SizeLayout,
    scan_box_columns,
    scan_box_columns_with_status,
    scan_size_columns,
    scan_size_columns_with_status,
)
from tests.fakes import FakeWorksheet


class TestBuildBoxColumns(unittest.TestCase):

    def test_nhan_cot_hop_le_va_loai_cot_dao_nguoc(self):
        result = build_box_columns(
            start_col=7,
            end_col=10,
            box_start_values=(1, 3, 109, 5),
            box_end_values=(2, 4, 108, 9),
            carton_count_values=(2, 2, 0, 5),
        )

        self.assertEqual(result, {7: (1, 2), 8: (3, 4), 10: (5, 9)})

    def test_loai_cot_co_nhan_chu(self):
        result = build_box_columns(
            start_col=7,
            end_col=9,
            box_start_values=(1, "Tot QTY", None),
            box_end_values=(2, None, " (KG)"),
            carton_count_values=(2, 108, None),
        )

        self.assertEqual(result, {7: (1, 2)})

    def test_cot_thung_le_duoc_gan_thung_cuoi_cong_mot(self):
        result = build_box_columns(
            start_col=7,
            end_col=9,
            box_start_values=(1, 3, None),
            box_end_values=(2, 4, None),
            carton_count_values=(2, 2, 0.4),
        )

        self.assertEqual(result[9], (5, 5))

    def test_khong_co_du_lieu_tra_ve_rong(self):
        result = build_box_columns(
            start_col=7,
            end_col=9,
            box_start_values=(None, None, None),
            box_end_values=(None, None, None),
            carton_count_values=(None, None, None),
        )

        self.assertEqual(result, {})


class TestScanBoxColumns(unittest.TestCase):

    def test_doc_dai_thung_tu_worksheet(self):
        cells = {
            (15, 7): 1, (16, 7): 2, (18, 7): 2,
            (15, 8): 3, (16, 8): 4, (18, 8): 2,
            (15, 9): "Tot QTY", (16, 9): None, (18, 9): 108,
        }
        worksheet = FakeWorksheet(cells)

        result = scan_box_columns(worksheet, 15, 16, 18, 7, 9)

        self.assertEqual(result, {7: (1, 2), 8: (3, 4)})


class TestScanSizeColumns(unittest.TestCase):

    def _worksheet_hai_size(self):
        cells = {
            (15, 7): 1, (16, 7): 2,
            (15, 8): 3, (16, 8): 4,
            (19, 6): "044", (19, 7): 20,
            (20, 6): "046", (20, 8): 20,
            (21, 6): "048",
        }
        return FakeWorksheet(cells)

    def test_chi_tra_ve_size_co_so_luong(self):
        result = scan_size_columns(
            self._worksheet_hai_size(), "F", 19, 21, {7: (1, 2), 8: (3, 4)}
        )

        self.assertEqual(sorted(result.keys()), ["044", "046"])
        self.assertEqual(result["044"].total_pcs, 20)
        self.assertEqual(result["044"].columns, [7])
        self.assertEqual(result["044"].row, 19)

    def test_size_tren_nhieu_cot_duoc_cong_don(self):
        cells = {
            (15, 7): 1, (16, 7): 5,
            (15, 8): 6, (16, 8): 6,
            (19, 6): "092", (19, 7): 50, (19, 8): 4,
        }
        worksheet = FakeWorksheet(cells)

        result = scan_size_columns(worksheet, "F", 19, 19, {7: (1, 5), 8: (6, 6)})

        self.assertEqual(result["092"].total_pcs, 54)
        self.assertEqual(result["092"].columns, [7, 8])

    def test_bo_qua_cot_khong_phai_cot_thung(self):
        cells = {
            (19, 6): "254", (19, 7): 10, (19, 37): 11.8,
        }
        worksheet = FakeWorksheet(cells)

        result = scan_size_columns(worksheet, "F", 19, 19, {7: (1, 1)})

        self.assertEqual(result["254"].total_pcs, 10)
        self.assertEqual(result["254"].columns, [7])

    def test_bo_qua_gia_tri_khong_parse_duoc(self):
        cells = {
            (19, 6): "044", (19, 7): "abc",
            (20, 6): "046", (20, 7): 10,
        }
        worksheet = FakeWorksheet(cells)

        result = scan_size_columns(worksheet, "F", 19, 20, {7: (1, 1)})

        self.assertEqual(list(result.keys()), ["046"])

    def test_khong_co_cot_thung_tra_ve_rong(self):
        result = scan_size_columns(self._worksheet_hai_size(), "F", 19, 21, {})

        self.assertEqual(result, {})


class FailingWorksheet(FakeWorksheet):
    def __init__(self, cells, fail_rows=(), fail_size_column=False, fail_block=False):
        super().__init__(cells)
        self.fail_rows = set(fail_rows)
        self.fail_size_column = fail_size_column
        self.fail_block = fail_block

    def Range(self, first, second=None):
        if second is None:
            if self.fail_size_column:
                raise RuntimeError("Excel dang ban")
            return super().Range(first)

        if first.Row == second.Row and first.Row in self.fail_rows:
            raise RuntimeError("Excel dang ban")

        if self.fail_block and first.Row != second.Row:
            raise RuntimeError("Excel dang ban")

        return super().Range(first, second)


class TestScanStatus(unittest.TestCase):

    def _cells(self):
        return {
            (15, 7): 1, (16, 7): 2, (18, 7): 2,
            (19, 6): "044", (19, 7): 10,
        }

    def test_doc_thanh_cong_bao_scan_ok(self):
        worksheet = FakeWorksheet(self._cells())

        box_columns, scan_ok = scan_box_columns_with_status(
            worksheet, start_col=7, end_col=10
        )

        self.assertTrue(scan_ok)
        self.assertEqual(box_columns, {7: (1, 2)})

    def test_sheet_trong_van_bao_scan_ok(self):
        worksheet = FakeWorksheet({})

        box_columns, scan_ok = scan_box_columns_with_status(
            worksheet, start_col=7, end_col=10
        )

        self.assertTrue(scan_ok)
        self.assertEqual(box_columns, {})

    def test_loi_doc_dong_thung_bao_scan_that_bai(self):
        worksheet = FailingWorksheet(self._cells(), fail_rows=(15,))

        box_columns, scan_ok = scan_box_columns_with_status(
            worksheet, start_col=7, end_col=10
        )

        self.assertFalse(scan_ok)
        self.assertEqual(box_columns, {})

    def test_loi_doc_cot_size_bao_scan_that_bai(self):
        worksheet = FailingWorksheet(self._cells(), fail_size_column=True)

        layouts, scan_ok = scan_size_columns_with_status(
            worksheet, "F", 19, 20, {7: (1, 2)}
        )

        self.assertFalse(scan_ok)
        self.assertEqual(layouts, {})

    def test_loi_doc_khoi_so_luong_bao_scan_that_bai(self):
        worksheet = FailingWorksheet(self._cells(), fail_block=True)

        layouts, scan_ok = scan_size_columns_with_status(
            worksheet, "F", 19, 20, {7: (1, 2)}
        )

        self.assertFalse(scan_ok)
        self.assertEqual(layouts, {})

    def test_doc_size_thanh_cong_bao_scan_ok(self):
        worksheet = FakeWorksheet(self._cells())

        layouts, scan_ok = scan_size_columns_with_status(
            worksheet, "F", 19, 20, {7: (1, 2)}
        )

        self.assertTrue(scan_ok)
        self.assertEqual(layouts["044"].total_pcs, 10)


if __name__ == '__main__':
    unittest.main()
