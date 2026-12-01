import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.quantity_service import (
    AUTO_SAVE_LAYOUT_MESSAGE,
    WriteTarget,
    auto_save_quantities,
    blank_sizes,
    build_allocation,
    compute_box_summary,
    parse_quantities,
    read_items_per_box,
    write_imported_quantities,
)
from excel_automation.quantity.carton_allocation_calculator import CartonAllocationCalculator


class FakeSheet:

    def __init__(self, values=None, last_column=8, formulas=None):
        self._values = values or {}
        self._formulas = formulas or {}
        self.UsedRange = SimpleNamespace(
            Column=1,
            Columns=SimpleNamespace(Count=last_column),
        )

    def Cells(self, row, column):
        return SimpleNamespace(
            Row=row,
            Column=column,
            Value=self._values.get((row, column)),
            Formula=self._formulas.get((row, column)),
        )

    def Range(self, first, second):
        row = first.Row
        values = tuple(
            self._values.get((row, column))
            for column in range(first.Column, second.Column + 1)
        )
        return SimpleNamespace(Value=(values,))


class TestReadItemsPerBox(unittest.TestCase):

    def test_extracts_the_divisor_from_the_g18_formula(self):
        sheet = FakeSheet(formulas={(18, 7): "=SUM(G19:G59)/20"})

        self.assertEqual(read_items_per_box(sheet), 20)

    def test_ignores_a_formula_that_does_not_end_in_a_divisor(self):
        sheet = FakeSheet(formulas={(18, 7): "=SUM(G19:G59)/20+1"})

        self.assertIsNone(read_items_per_box(sheet))

    def test_returns_none_when_g18_holds_no_formula(self):
        sheet = FakeSheet(formulas={})

        self.assertIsNone(read_items_per_box(sheet))


class TestParseQuantities(unittest.TestCase):

    def test_drops_blank_zero_negative_and_fractional_entries(self):
        raw = {"038": "12", "040": "", "042": "0", "044": "-5", "046": "7.5", "048": " 9 "}

        self.assertEqual(parse_quantities(raw), {"038": 12, "048": 9})


class TestComputeBoxSummary(unittest.TestCase):

    def test_counts_full_boxes_and_combined_boxes_together(self):
        summary = compute_box_summary({"038": 45, "040": 35}, 20)

        self.assertEqual(summary["total_qty"], 80)
        self.assertEqual(summary["full_boxes"], 3)
        self.assertEqual(summary["combined_boxes"], 1)
        self.assertEqual(summary["total_boxes"], 4)

    def test_packs_leftovers_of_two_sizes_into_one_shared_carton(self):
        summary = compute_box_summary({"038": 45, "040": 35}, 20)

        self.assertEqual(summary["combined_cartons"], [
            {
                "sizes": ["038", "040"],
                "quantities": {"038": 5, "040": 15},
                "total_pcs": 20,
                "is_full": True,
            }
        ])

    def test_reports_a_leftover_carton_that_never_filled_up(self):
        summary = compute_box_summary({"038": 5, "040": 5}, 20)

        self.assertEqual(summary["combined_boxes"], 1)
        self.assertFalse(summary["combined_cartons"][0]["is_full"])

    def test_reports_nothing_allocatable_when_items_per_box_is_unknown(self):
        summary = compute_box_summary({"038": 45}, None)

        self.assertEqual(summary["total_qty"], 45)
        self.assertIsNone(summary["items_per_box"])
        self.assertEqual(summary["total_boxes"], 0)
        self.assertEqual(summary["allocations"], [])


class FakeDisplayManager:

    def __init__(self, written=0, columns_used=0, skipped=()):
        self._written = written
        self._columns_used = columns_used
        self.last_skipped_sizes = list(skipped)
        self.calls = []

    def write_allocated_quantities_to_excel(self, excel_app, worksheet, result, sizes, column):
        self.calls.append(("allocated", tuple(sizes), column, result))
        return self._written, self._columns_used

    def write_quantities_to_excel(
        self, excel_app, worksheet, sizes, quantities, column, column_map=None
    ):
        self.calls.append(("plain", tuple(sizes), dict(quantities), column, column_map))
        return self._written


def target_for(display_manager):
    return WriteTarget(
        excel_app=object(),
        worksheet=object(),
        display_manager=display_manager,
        size_column="F",
    )


def allocation_for(quantities, items_per_box=20):
    return CartonAllocationCalculator(items_per_box).get_full_result(quantities)


class ClearCounter:

    def __init__(self, log=None):
        self.count = 0
        self._log = log

    def __call__(self):
        self.count += 1
        if self._log is not None:
            self._log.append(("clear",))
        return 0


class TestBuildAllocation(unittest.TestCase):

    def test_needs_both_a_box_size_and_quantities(self):
        self.assertIsNone(build_allocation({"038": 45}, None))
        self.assertIsNone(build_allocation({}, 20))

    def test_splits_by_the_box_size(self):
        allocation = build_allocation({"038": 45}, 20)

        self.assertEqual(allocation.allocations["038"].full_boxes, 2)
        self.assertEqual(allocation.allocations["038"].remainder, 5)


class TestBlankSizes(unittest.TestCase):

    def test_lists_ticked_sizes_whose_box_is_empty_or_missing(self):
        blanks = blank_sizes(["038", "040", "042"], {"038": " ", "040": "5"})

        self.assertEqual(blanks, ["038", "042"])

    def test_ignores_sizes_that_are_not_ticked(self):
        self.assertEqual(blank_sizes(["040"], {"038": "", "040": "5"}), [])


class TestAutoSaveQuantities(unittest.TestCase):

    def run_auto_save(self, display_manager, **overrides):
        kwargs = {
            "selected_sizes": ["038"],
            "raw_quantities": {"038": "45"},
            "items_per_box": None,
            "size_column_map": None,
            "size_column_scan_ok": True,
        }
        kwargs.update(overrides)
        return auto_save_quantities(target_for(display_manager), **kwargs)

    def test_saves_quietly_and_reports_only_a_status(self):
        display_manager = FakeDisplayManager(written=2)

        outcome = self.run_auto_save(display_manager)

        self.assertTrue(outcome["saved"])
        self.assertEqual(outcome["status"], "✓ Đã tự động lưu 2 cells vào Excel")
        self.assertNotIn("message", outcome)

    def test_gives_up_without_a_word_when_nothing_was_typed(self):
        display_manager = FakeDisplayManager(written=2)

        outcome = self.run_auto_save(display_manager, raw_quantities={"038": ""})

        self.assertFalse(outcome["saved"])
        self.assertIsNone(outcome["status"])
        self.assertEqual(display_manager.calls, [])

    def test_gives_up_without_a_word_when_no_size_is_ticked(self):
        display_manager = FakeDisplayManager(written=2)

        outcome = self.run_auto_save(display_manager, selected_sizes=[])

        self.assertFalse(outcome["saved"])
        self.assertIsNone(outcome["status"])
        self.assertEqual(display_manager.calls, [])

    def test_explains_itself_only_when_the_layout_is_unreadable(self):
        display_manager = FakeDisplayManager(written=2)

        outcome = self.run_auto_save(display_manager, size_column_scan_ok=False)

        self.assertFalse(outcome["saved"])
        self.assertEqual(outcome["status"], AUTO_SAVE_LAYOUT_MESSAGE)
        self.assertEqual(display_manager.calls, [])

    def test_stays_silent_when_there_is_nothing_to_save_and_no_layout_either(self):
        outcome = self.run_auto_save(
            FakeDisplayManager(),
            raw_quantities={"038": ""},
            size_column_scan_ok=False,
        )

        self.assertIsNone(outcome["status"])

    def test_passes_values_typed_against_sizes_that_are_not_ticked(self):
        display_manager = FakeDisplayManager(written=2)

        self.run_auto_save(
            display_manager,
            selected_sizes=["038"],
            raw_quantities={"038": "45", "040": "35"},
        )

        self.assertEqual(display_manager.calls[0][2], {"038": 45, "040": 35})

    def test_names_the_sizes_it_could_not_place(self):
        display_manager = FakeDisplayManager(written=1, skipped=["040"])

        outcome = self.run_auto_save(display_manager)

        self.assertEqual(
            outcome["status"],
            "✓ Đã tự động lưu 1 cells vào Excel - Bỏ qua 1 size: 040",
        )

    def test_a_blank_box_asks_for_the_mapped_cell_to_be_cleared(self):
        display_manager = FakeDisplayManager(written=2)

        outcome = self.run_auto_save(
            display_manager,
            selected_sizes=["038", "040"],
            raw_quantities={"038": "", "040": "12"},
            size_column_map={"038": [7], "040": [8]},
        )

        self.assertTrue(outcome["saved"])
        self.assertEqual(display_manager.calls[0][2], {"038": None, "040": 12})
        self.assertEqual(display_manager.calls[0][4], {"038": [7], "040": [8]})

    def test_all_blank_boxes_still_save_when_a_cell_can_be_cleared(self):
        display_manager = FakeDisplayManager(written=1)

        outcome = self.run_auto_save(
            display_manager,
            raw_quantities={"038": ""},
            size_column_map={"038": [7]},
        )

        self.assertTrue(outcome["saved"])
        self.assertEqual(display_manager.calls[0][2], {"038": None})

    def test_all_blank_boxes_do_nothing_when_no_size_owns_one_column(self):
        display_manager = FakeDisplayManager(written=1)

        outcome = self.run_auto_save(
            display_manager,
            raw_quantities={"038": ""},
            size_column_map={"038": [7, 8]},
        )

        self.assertFalse(outcome["saved"])
        self.assertEqual(display_manager.calls, [])

    def test_text_that_is_not_a_number_leaves_the_cell_alone(self):
        display_manager = FakeDisplayManager(written=1)

        self.run_auto_save(
            display_manager,
            selected_sizes=["038", "040"],
            raw_quantities={"038": "abc", "040": "12"},
            size_column_map={"038": [7], "040": [8]},
        )

        self.assertEqual(display_manager.calls[0][2], {"040": 12})

    def test_allocates_from_the_quantities_it_was_given(self):
        display_manager = FakeDisplayManager(written=8, columns_used=4)

        outcome = self.run_auto_save(display_manager, items_per_box=20)

        mode, sizes, column, allocation = display_manager.calls[0]
        self.assertEqual(mode, "allocated")
        self.assertEqual(allocation.allocations["038"].total_pcs, 45)
        self.assertEqual(outcome["status"], "✓ Đã tự động lưu 8 cells vào Excel")

    def test_clears_the_old_block_before_an_allocated_write(self):
        display_manager = FakeDisplayManager(written=8, columns_used=4)
        clear_block = ClearCounter(display_manager.calls)

        self.run_auto_save(display_manager, items_per_box=20, clear_block=clear_block)

        self.assertEqual([call[0] for call in display_manager.calls], ["clear", "allocated"])

    def test_never_allocates_or_clears_the_block_when_the_sheet_has_a_layout(self):
        display_manager = FakeDisplayManager(written=1)
        clear_block = ClearCounter()

        self.run_auto_save(
            display_manager,
            items_per_box=20,
            size_column_map={"038": [7]},
            clear_block=clear_block,
        )

        self.assertEqual([call[0] for call in display_manager.calls], ["plain"])
        self.assertEqual(clear_block.count, 0)

    def test_does_not_clear_the_block_for_a_plain_write(self):
        display_manager = FakeDisplayManager(written=1)
        clear_block = ClearCounter()

        self.run_auto_save(display_manager, clear_block=clear_block)

        self.assertEqual(clear_block.count, 0)


class TestWriteImportedQuantities(unittest.TestCase):

    def run_import(self, display_manager, **overrides):
        kwargs = {
            "size_quantities": {"038": 45},
            "available_sizes": ["038", "040"],
            "allocation": None,
        }
        kwargs.update(overrides)
        return write_imported_quantities(target_for(display_manager), **kwargs)

    def test_writes_only_sizes_the_sheet_already_shows(self):
        display_manager = FakeDisplayManager(written=1)

        outcome = self.run_import(
            display_manager,
            size_quantities={"038": 45, "099": 10},
            available_sizes=["038", "040"],
        )

        self.assertEqual(outcome["selected_sizes"], ["038"])
        self.assertEqual(display_manager.calls[0][1], ("038",))

    def test_never_sends_a_column_map(self):
        display_manager = FakeDisplayManager(written=1)

        self.run_import(display_manager)

        self.assertIsNone(display_manager.calls[0][4])

    def test_uses_the_allocation_when_there_is_one(self):
        display_manager = FakeDisplayManager(written=8, columns_used=4)

        self.run_import(display_manager, allocation=allocation_for({"038": 45}))

        self.assertEqual([call[0] for call in display_manager.calls], ["allocated"])

    def test_clears_old_numbers_first_with_or_without_an_allocation(self):
        for allocation in (None, allocation_for({"038": 45})):
            display_manager = FakeDisplayManager(written=1)
            clear_block = ClearCounter(display_manager.calls)

            self.run_import(display_manager, allocation=allocation, clear_block=clear_block)

            self.assertEqual(display_manager.calls[0], ("clear",))
            self.assertEqual(len(display_manager.calls), 2)

    def test_reports_the_count_and_nothing_to_show_the_user(self):
        outcome = self.run_import(FakeDisplayManager(written=3))

        self.assertEqual(outcome["written_count"], 3)
        self.assertNotIn("message", outcome)
        self.assertNotIn("status", outcome)


if __name__ == "__main__":
    unittest.main()
