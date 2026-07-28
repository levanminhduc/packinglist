import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.box_column_scanner import build_box_columns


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


if __name__ == '__main__':
    unittest.main()
