import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.quantity.box_column_planner import count_box_columns, plan_box_columns
from excel_automation.quantity.carton_allocation_calculator import CartonAllocationCalculator


def allocate(size_quantities, items_per_box=20):
    return CartonAllocationCalculator(items_per_box).get_full_result(size_quantities)


class TestPlanBoxColumns(unittest.TestCase):

    def test_moi_size_chia_het_chiem_mot_cot(self):
        plan = plan_box_columns(allocate({"S": 100, "M": 40}), ["S", "M"])

        self.assertEqual(
            [(a.size, a.column, a.quantity) for a in plan],
            [("S", 7, 100), ("M", 8, 40)]
        )

    def test_so_thung_chay_lien_tuc_qua_cac_cot(self):
        plan = plan_box_columns(allocate({"S": 100, "M": 40}), ["S", "M"])

        self.assertEqual([(a.box_start, a.box_end) for a in plan], [(1, 5), (6, 7)])

    def test_size_khong_du_mot_thung_khong_chiem_cot_nguyen(self):
        plan = plan_box_columns(allocate({"XS": 10, "S": 100}), ["XS", "S"])

        self.assertEqual(
            [(a.size, a.column, a.is_combined) for a in plan],
            [("S", 7, False), ("XS", 8, True)]
        )

    def test_thung_ghep_nhieu_size_dung_chung_mot_cot(self):
        plan = plan_box_columns(allocate({"S": 10, "M": 10}), ["S", "M"])

        self.assertEqual(
            [(a.size, a.column, a.quantity, a.box_start) for a in plan],
            [("S", 7, 10, 1), ("M", 7, 10, 1)]
        )

    def test_size_du_van_ghi_phan_thung_nguyen_o_cot_rieng(self):
        plan = plan_box_columns(allocate({"S": 130}), ["S"])

        self.assertEqual(
            [(a.size, a.column, a.quantity, a.is_combined) for a in plan],
            [("S", 7, 120, False), ("S", 8, 10, True)]
        )

    def test_bay_size_chu_cua_po_9013568_can_bay_cot(self):
        sizes = ["XS", "S", "M", "L", "XL", "XXL", "XXXL"]
        plan = plan_box_columns(
            allocate({"XS": 10, "S": 100, "M": 340, "L": 380, "XL": 200, "XXL": 80, "XXXL": 40}),
            sizes
        )

        self.assertEqual(
            [(a.size, a.column) for a in plan],
            [("S", 7), ("M", 8), ("L", 9), ("XL", 10), ("XXL", 11), ("XXXL", 12), ("XS", 13)]
        )
        self.assertEqual(count_box_columns(plan), 7)

    def test_size_ngoai_ket_qua_phan_bo_bi_bo_qua(self):
        plan = plan_box_columns(allocate({"S": 100}), ["S", "M"])

        self.assertEqual([a.size for a in plan], ["S"])

    def test_cot_bat_dau_co_the_doi(self):
        plan = plan_box_columns(allocate({"S": 100, "M": 40}), ["S", "M"], start_column=10)

        self.assertEqual([a.column for a in plan], [10, 11])


class TestCountBoxColumns(unittest.TestCase):

    def test_dem_theo_so_cot_khac_nhau_khong_theo_so_dong(self):
        plan = plan_box_columns(allocate({"S": 10, "M": 10}), ["S", "M"])

        self.assertEqual(len(plan), 2)
        self.assertEqual(count_box_columns(plan), 1)

    def test_khong_co_size_thi_khong_can_cot(self):
        self.assertEqual(count_box_columns(plan_box_columns(allocate({}), [])), 0)


if __name__ == "__main__":
    unittest.main()
