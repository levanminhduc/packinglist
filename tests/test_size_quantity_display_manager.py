import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from tests.fakes import FakeSizeFilterConfig, FakeWorksheet


class RecordingWorksheet(FakeWorksheet):
    def __init__(self, cells, used_last_column: int = 38):
        super().__init__(cells, used_last_column)
        self.writes = {}

    def Cells(self, row: int, column: int):
        worksheet = self

        class RecordingCell:
            Row = row
            Column = column

            @property
            def Value(self):
                return worksheet.cells.get((row, column))

            @Value.setter
            def Value(self, value):
                worksheet.writes[(row, column)] = value
                worksheet.cells[(row, column)] = value

        return RecordingCell()


def make_excel_app():
    return SimpleNamespace(ScreenUpdating=True, Calculation=-4105)


def make_manager():
    from excel_automation.size_quantity_display_manager import SizeQuantityDisplayManager

    return SizeQuantityDisplayManager(FakeSizeFilterConfig())


class TestWriteQuantitiesColumnMap(unittest.TestCase):

    def _cells(self):
        cells = {}
        for row in range(19, 22):
            cells[(row, 1)] = f"r{row}"
        cells[(19, 6)] = "044"
        cells[(20, 6)] = "046"
        cells[(21, 6)] = "048"
        return cells

    def test_khong_co_column_map_giu_hanh_vi_theo_vi_tri(self):
        worksheet = RecordingWorksheet(self._cells())
        manager = make_manager()

        manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046"], {"044": 20, "046": 30}, {}, "F",
            start_row=19, end_row=21
        )

        self.assertEqual(worksheet.writes[(19, 7)], 20)
        self.assertEqual(worksheet.writes[(20, 8)], 30)

    def test_column_map_ghi_dung_cot_that(self):
        worksheet = RecordingWorksheet(self._cells())
        manager = make_manager()

        manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046"], {"044": 20, "046": 30}, {}, "F",
            start_row=19, end_row=21,
            column_map={"044": [7], "046": [12]}
        )

        self.assertEqual(worksheet.writes[(19, 7)], 20)
        self.assertEqual(worksheet.writes[(20, 12)], 30)
        self.assertNotIn((20, 8), worksheet.writes)

    def test_size_nhieu_cot_bi_bo_qua(self):
        worksheet = RecordingWorksheet(self._cells())
        manager = make_manager()

        written = manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046"], {"044": 20, "046": 30}, {}, "F",
            start_row=19, end_row=21,
            column_map={"044": [7], "046": [12, 13]}
        )

        self.assertEqual(worksheet.writes[(19, 7)], 20)
        self.assertNotIn((20, 12), worksheet.writes)
        self.assertNotIn((20, 13), worksheet.writes)
        self.assertEqual(written, 1)

    def test_size_vang_mat_trong_column_map_bi_bo_qua(self):
        worksheet = RecordingWorksheet(self._cells())
        manager = make_manager()

        written = manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046"], {"044": 20, "046": 30}, {}, "F",
            start_row=19, end_row=21,
            column_map={"044": [12]}
        )

        self.assertEqual(worksheet.writes[(19, 12)], 20)
        self.assertNotIn((20, 8), worksheet.writes)
        self.assertNotIn((20, 7), worksheet.writes)
        self.assertEqual(written, 1)

    def test_size_vang_mat_khong_ghi_de_cot_cua_size_khac(self):
        worksheet = RecordingWorksheet(self._cells())
        manager = make_manager()

        manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046", "048"], {"044": 20, "046": 30, "048": 40}, {}, "F",
            start_row=19, end_row=21,
            column_map={"044": [8], "048": [9]}
        )

        self.assertEqual(worksheet.writes[(19, 8)], 20)
        self.assertEqual(worksheet.writes[(21, 9)], 40)
        self.assertEqual(
            sorted(worksheet.writes.keys()),
            [(19, 8), (21, 9)]
        )

    def test_size_bi_bo_qua_khong_bi_xoa_khoi_sheet(self):
        cells = self._cells()
        cells[(20, 12)] = 30
        worksheet = RecordingWorksheet(cells)
        manager = make_manager()

        manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046"], {"044": 20, "046": None}, {"046": 30}, "F",
            start_row=19, end_row=21,
            column_map={"044": [7]}
        )

        self.assertEqual(worksheet.cells[(20, 12)], 30)
        self.assertEqual(list(worksheet.writes.keys()), [(19, 7)])


if __name__ == '__main__':
    unittest.main()
