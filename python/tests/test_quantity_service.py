import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.quantity_service import (
    auto_save_quantities,
    check_write_preconditions,
    write_dialog_quantities,
    write_imported_quantities,
    compute_box_count,
    compute_box_summary,
    parse_quantities,
    perform_write,
    read_items_per_box,
    read_total_qty,
    render_write_message,
    select_quantities,
    validate_quantities,
    write_quantities,
)
from backend.quantity_service import LAYOUT_NOT_SCANNED_MESSAGE
from backend.rpc_server import RpcError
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


class TestReadTotalQty(unittest.TestCase):

    def test_reads_the_total_from_the_last_column_not_the_label_column(self):
        sheet = FakeSheet(last_column=8, values={(15, 3): "Tot QTY", (15, 8): 1200})

        self.assertEqual(read_total_qty(sheet), 1200)

    def test_falls_through_to_row_16_when_row_15_has_no_label(self):
        sheet = FakeSheet(last_column=8, values={(16, 2): "Total QTY", (16, 8): 850})

        self.assertEqual(read_total_qty(sheet), 850)

    def test_returns_none_when_no_label_in_either_row(self):
        sheet = FakeSheet(last_column=8, values={(15, 3): "Màu", (16, 3): "PO"})

        self.assertIsNone(read_total_qty(sheet))

    def test_keeps_scanning_when_the_total_cell_is_not_a_number(self):
        sheet = FakeSheet(
            last_column=8,
            values={(15, 3): "Tot QTY", (15, 8): "n/a", (16, 3): "Tot QTY", (16, 8): 640},
        )

        self.assertEqual(read_total_qty(sheet), 640)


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


class TestValidateQuantities(unittest.TestCase):

    def test_accepts_both_ends_of_the_allowed_range(self):
        self.assertIsNone(validate_quantities({"038": "1", "040": "5000"}))

    def test_rejects_zero(self):
        error = validate_quantities({"038": "0"})

        self.assertEqual(error["size"], "038")
        self.assertEqual(error["code"], "OUT_OF_RANGE")

    def test_rejects_above_five_thousand(self):
        error = validate_quantities({"038": "5001"})

        self.assertEqual(error["code"], "OUT_OF_RANGE")

    def test_rejects_a_value_that_is_not_a_whole_number(self):
        error = validate_quantities({"042": "12.5"})

        self.assertEqual(error["size"], "042")
        self.assertEqual(error["code"], "NOT_A_NUMBER")

    def test_skips_blank_entries(self):
        self.assertIsNone(validate_quantities({"038": "", "040": "  ", "042": "12"}))

    def test_reports_the_first_offending_size_only(self):
        error = validate_quantities({"038": "12", "040": "9999", "042": "abc"})

        self.assertEqual(error["size"], "040")


class TestParseQuantities(unittest.TestCase):

    def test_drops_blank_zero_negative_and_fractional_entries(self):
        raw = {"038": "12", "040": "", "042": "0", "044": "-5", "046": "7.5", "048": " 9 "}

        self.assertEqual(parse_quantities(raw), {"038": 12, "048": 9})


class TestComputeBoxCount(unittest.TestCase):

    def test_rounds_a_partial_box_up(self):
        self.assertEqual(compute_box_count({"038": 25}, 20), 2)

    def test_returns_zero_when_items_per_box_is_unknown(self):
        self.assertEqual(compute_box_count({"038": 25}, None), 0)
        self.assertEqual(compute_box_count({"038": 25}, 0), 0)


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

    def test_summary_total_agrees_with_the_simple_box_count(self):
        for quantities in ({"038": 45, "040": 35}, {"038": 19, "040": 19}, {"038": 1}):
            with self.subTest(quantities=quantities):
                self.assertEqual(
                    compute_box_summary(quantities, 20)["total_boxes"],
                    compute_box_count(quantities, 20),
                )


class FakeDisplayManager:

    def __init__(self, written=0, columns_used=0, skipped=()):
        self._written = written
        self._columns_used = columns_used
        self.last_skipped_sizes = list(skipped)
        self.calls = []

    def get_current_quantities(self, worksheet, sizes, column, column_map=None):
        self.calls.append(("current", tuple(sizes), column, column_map))
        return {size: 0 for size in sizes}

    def write_allocated_quantities_to_excel(self, excel_app, worksheet, result, sizes, column):
        self.calls.append(("allocated", tuple(sizes), column))
        return self._written, self._columns_used

    def write_quantities_to_excel(
        self, excel_app, worksheet, sizes, quantities, current, column, column_map=None
    ):
        self.calls.append(("plain", tuple(sizes), dict(quantities), column, column_map))
        return self._written


def allocation_for(quantities, items_per_box=20):
    return CartonAllocationCalculator(items_per_box).get_full_result(quantities)


def run_write(display_manager, **overrides):
    kwargs = {
        "excel_app": object(),
        "worksheet": object(),
        "display_manager": display_manager,
        "column": "F",
        "selected_sizes": ["038"],
        "raw_quantities": {"038": "45"},
        "allocation_result": None,
        "items_per_box": None,
        "size_column_map": None,
        "size_column_scan_ok": True,
    }
    kwargs.update(overrides)
    return write_quantities(**kwargs)


class TestWriteQuantitiesGuards(unittest.TestCase):

    def test_refuses_when_no_size_is_selected(self):
        with self.assertRaises(RpcError) as caught:
            run_write(FakeDisplayManager(), selected_sizes=[])

        self.assertEqual(caught.exception.code, "NO_SIZE_SELECTED")
        self.assertEqual(
            caught.exception.message,
            "Vui lòng chọn ít nhất một size để ghi số lượng!",
        )

    def test_refuses_when_a_quantity_fails_validation(self):
        with self.assertRaises(RpcError) as caught:
            run_write(FakeDisplayManager(), raw_quantities={"038": "9999"})

        self.assertEqual(caught.exception.code, "OUT_OF_RANGE")
        self.assertIn("Size 038: Số lượng phải từ 1 đến 5000!", caught.exception.message)

    def test_validates_sizes_that_are_not_selected(self):
        with self.assertRaises(RpcError) as caught:
            run_write(
                FakeDisplayManager(),
                selected_sizes=["038"],
                raw_quantities={"038": "45", "040": "abc"},
            )

        self.assertEqual(caught.exception.code, "NOT_A_NUMBER")

    def test_refuses_when_no_selected_size_carries_a_quantity(self):
        with self.assertRaises(RpcError) as caught:
            run_write(
                FakeDisplayManager(),
                selected_sizes=["038"],
                raw_quantities={"038": "", "040": "45"},
            )

        self.assertEqual(caught.exception.code, "NO_QUANTITY_ENTERED")
        self.assertEqual(
            caught.exception.message,
            "Vui lòng nhập số lượng cho ít nhất một size!",
        )

    def test_refuses_when_the_sheet_layout_was_never_read(self):
        with self.assertRaises(RpcError) as caught:
            run_write(FakeDisplayManager(), size_column_scan_ok=False)

        self.assertEqual(caught.exception.code, "LAYOUT_NOT_SCANNED")
        self.assertEqual(
            caught.exception.message,
            "Chưa đọc được layout thùng của sheet này (lỗi đọc Excel).\n\n"
            "Để tránh ghi sai cột, thao tác đã bị hủy.\n"
            "Vui lòng bấm '🔄 Refresh Số Liệu' rồi thử lại.",
        )

    def test_writes_nothing_when_a_guard_refuses(self):
        display_manager = FakeDisplayManager()

        with self.assertRaises(RpcError):
            run_write(display_manager, size_column_scan_ok=False)

        self.assertEqual(display_manager.calls, [])


class TestWriteQuantitiesAllocatedBranch(unittest.TestCase):

    def setUp(self):
        self.display_manager = FakeDisplayManager(written=8, columns_used=4)
        self.result = run_write(
            self.display_manager,
            selected_sizes=["038", "040"],
            raw_quantities={"038": "45", "040": "35"},
            allocation_result=allocation_for({"038": 45, "040": 35}),
            items_per_box=20,
        )

    def test_uses_the_allocated_writer(self):
        self.assertEqual(self.result["mode"], "allocated")
        self.assertIn("allocated", [call[0] for call in self.display_manager.calls])

    def test_reports_cells_columns_and_the_box_breakdown(self):
        self.assertEqual(self.result["written_count"], 8)
        self.assertEqual(self.result["columns_used"], 4)
        self.assertEqual(
            self.result["message"],
            "Đã ghi 8 cells, 4 cột!\n"
            "Tổng: 4 thùng (3 nguyên + 1 ghép)\n\n"
            "Chi tiết:\n"
            "  038: 45 pcs -> 2 thùng + 5 dư\n"
            "  040: 35 pcs -> 1 thùng + 15 dư\n"
            "\n"
            "Thùng ghép:\n"
            "  Thùng 1: 038(5) + 040(15) = 20 pcs",
        )

    def test_status_line_repeats_the_box_breakdown(self):
        self.assertEqual(self.result["status"], "Đã ghi 4 thùng (3 nguyên + 1 ghép)")

    def test_omits_the_remainder_clause_for_a_size_that_divides_evenly(self):
        result = run_write(
            FakeDisplayManager(written=2, columns_used=2),
            selected_sizes=["038"],
            raw_quantities={"038": "40"},
            allocation_result=allocation_for({"038": 40}),
            items_per_box=20,
        )

        self.assertIn("  038: 40 pcs -> 2 thùng\n", result["message"] + "\n")
        self.assertNotIn("dư", result["message"])

    def test_falls_back_to_the_plain_writer_when_columns_are_already_mapped(self):
        display_manager = FakeDisplayManager(written=2)

        result = run_write(
            display_manager,
            allocation_result=allocation_for({"038": 45}),
            items_per_box=20,
            size_column_map={"038": 7},
        )

        self.assertEqual(result["mode"], "plain")
        self.assertIn("plain", [call[0] for call in display_manager.calls])

    def test_falls_back_to_the_plain_writer_without_items_per_box(self):
        result = run_write(
            FakeDisplayManager(written=2),
            allocation_result=allocation_for({"038": 45}),
            items_per_box=None,
        )

        self.assertEqual(result["mode"], "plain")


class TestWriteQuantitiesPlainBranch(unittest.TestCase):

    def test_lists_every_size_written(self):
        result = run_write(
            FakeDisplayManager(written=2),
            selected_sizes=["038", "040"],
            raw_quantities={"038": "45", "040": "35"},
        )

        self.assertEqual(
            result["message"],
            "Đã ghi 2 cells số lượng vào Excel!\n\n"
            "Chi tiết:\n"
            "  Size 038: 45 pcs\n"
            "  Size 040: 35 pcs",
        )
        self.assertEqual(result["status"], "Đã ghi 2 cells số lượng")

    def test_warns_about_sizes_that_have_no_column_of_their_own(self):
        result = run_write(FakeDisplayManager(written=1, skipped=["040", "042"]))

        self.assertTrue(result["message"].endswith(
            "\n\n⚠ CHƯA GHI được 2 size: 040, 042\n"
            "Các size này không có cột thùng riêng trong sheet.\n"
            "Hãy thêm cột thùng trong Excel rồi bấm "
            "'🔄 Refresh Số Liệu', hoặc nhập trực tiếp trong Excel."
        ))
        self.assertEqual(
            result["status"],
            "Đã ghi 1 cells số lượng - Bỏ qua 2 size: 040, 042",
        )

    def test_warns_that_from_to_ctn_is_now_stale(self):
        result = run_write(
            FakeDisplayManager(written=1),
            size_column_map={"038": 7},
        )

        self.assertTrue(result["message"].endswith(
            "\n\n⚠ Số lượng đã ghi vào các cột sẵn có. "
            "Dòng 15/16 (From/To Ctn) KHÔNG được cập nhật lại, "
            "nên số thùng có thể không còn khớp. "
            "Vui lòng kiểm tra lại From/To Ctn trước khi xuất Box List."
        ))

    def test_stays_quiet_about_from_to_ctn_when_nothing_was_written(self):
        result = run_write(
            FakeDisplayManager(written=0),
            size_column_map={"038": 7},
        )

        self.assertNotIn("From/To Ctn", result["message"])

    def test_stays_quiet_about_from_to_ctn_without_a_column_map(self):
        result = run_write(FakeDisplayManager(written=1), size_column_map=None)

        self.assertNotIn("From/To Ctn", result["message"])

    def test_passes_only_selected_sizes_with_a_quantity_to_the_writer(self):
        display_manager = FakeDisplayManager(written=1)

        run_write(
            display_manager,
            selected_sizes=["038", "040"],
            raw_quantities={"038": "45", "040": "", "042": "12"},
        )

        plain = [call for call in display_manager.calls if call[0] == "plain"][0]
        self.assertEqual(plain[1], ("038", "040"))
        self.assertEqual(plain[2], {"038": 45})

    def test_reads_current_quantities_before_writing(self):
        display_manager = FakeDisplayManager(written=1)

        run_write(display_manager, size_column_map={"038": 7})

        self.assertEqual([call[0] for call in display_manager.calls], ["current", "plain"])
        self.assertEqual(display_manager.calls[0][3], {"038": 7})

    def test_sends_no_column_map_when_the_map_is_empty(self):
        display_manager = FakeDisplayManager(written=1)

        run_write(display_manager, size_column_map={})

        self.assertIsNone(display_manager.calls[0][3])
        self.assertIsNone(display_manager.calls[1][4])


class TestCheckWritePreconditions(unittest.TestCase):

    def test_reports_a_refusal_instead_of_raising_it(self):
        refusal = check_write_preconditions([], {"038": "45"})

        self.assertEqual(refusal["code"], "NO_SIZE_SELECTED")

    def test_says_nothing_when_everything_is_in_order(self):
        self.assertIsNone(check_write_preconditions(["038"], {"038": "45"}))

    def test_checks_the_selection_before_the_values(self):
        refusal = check_write_preconditions([], {"038": "abc"})

        self.assertEqual(refusal["code"], "NO_SIZE_SELECTED")

    def test_checks_the_values_before_the_layout(self):
        refusal = check_write_preconditions(["038"], {"038": "abc"}, size_column_scan_ok=False)

        self.assertEqual(refusal["code"], "NOT_A_NUMBER")


class TestSelectQuantities(unittest.TestCase):

    def test_keeps_only_selected_sizes_that_carry_a_number(self):
        selected = select_quantities(["038", "040"], {"038": "45", "040": "", "042": "12"})

        self.assertEqual(selected, {"038": 45})


class TestPerformWriteOptions(unittest.TestCase):

    def test_can_skip_reading_the_current_quantities(self):
        display_manager = FakeDisplayManager(written=1)

        perform_write(
            excel_app=object(),
            worksheet=object(),
            display_manager=display_manager,
            column="F",
            selected_sizes=["038"],
            size_quantities={"038": 45},
            read_current=False,
        )

        self.assertEqual([call[0] for call in display_manager.calls], ["plain"])

    def test_returns_only_facts_without_any_wording(self):
        display_manager = FakeDisplayManager(written=1, skipped=["040"])

        outcome = perform_write(
            excel_app=object(),
            worksheet=object(),
            display_manager=display_manager,
            column="F",
            selected_sizes=["038"],
            size_quantities={"038": 45},
        )

        self.assertEqual(outcome, {
            "mode": "plain",
            "written_count": 1,
            "columns_used": None,
            "skipped_sizes": ["040"],
        })

    def test_the_allocated_branch_also_returns_only_facts(self):
        display_manager = FakeDisplayManager(written=8, columns_used=4)

        outcome = perform_write(
            excel_app=object(),
            worksheet=object(),
            display_manager=display_manager,
            column="F",
            selected_sizes=["038"],
            size_quantities={"038": 45},
            allocation_result=allocation_for({"038": 45}),
            items_per_box=20,
        )

        self.assertEqual(outcome, {
            "mode": "allocated",
            "written_count": 8,
            "columns_used": 4,
            "skipped_sizes": [],
        })


class TestRenderWriteMessage(unittest.TestCase):

    def test_shows_a_cleared_size_as_deleted(self):
        rendered = render_write_message(
            {"mode": "plain", "written_count": 1, "columns_used": None, "skipped_sizes": []},
            {"038": None},
        )

        self.assertIn("  Size 038: Đã xóa pcs", rendered["message"])

    def test_renders_without_touching_excel(self):
        rendered = render_write_message(
            {"mode": "plain", "written_count": 2, "columns_used": None, "skipped_sizes": []},
            {"038": 45},
        )

        self.assertEqual(rendered["status"], "Đã ghi 2 cells số lượng")


class TestAutoSaveQuantities(unittest.TestCase):

    def run_auto_save(self, display_manager, **overrides):
        kwargs = {
            "excel_app": object(),
            "worksheet": object(),
            "display_manager": display_manager,
            "column": "F",
            "selected_sizes": ["038"],
            "raw_quantities": {"038": "45"},
            "allocation_result": None,
            "items_per_box": None,
            "size_column_map": None,
            "size_column_scan_ok": True,
        }
        kwargs.update(overrides)
        return auto_save_quantities(**kwargs)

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

    def test_never_raises_the_refusals_that_the_manual_write_raises(self):
        outcome = self.run_auto_save(FakeDisplayManager(), selected_sizes=[])

        self.assertFalse(outcome["saved"])

    def test_explains_itself_only_when_the_layout_is_unreadable(self):
        display_manager = FakeDisplayManager(written=2)

        outcome = self.run_auto_save(display_manager, size_column_scan_ok=False)

        self.assertFalse(outcome["saved"])
        self.assertEqual(
            outcome["status"],
            "Chưa đọc được layout sheet - bỏ qua tự động lưu, hãy bấm 🔄 Refresh Số Liệu",
        )
        self.assertEqual(display_manager.calls, [])

    def test_stays_silent_when_there_is_nothing_to_save_and_no_layout_either(self):
        outcome = self.run_auto_save(
            FakeDisplayManager(),
            raw_quantities={"038": ""},
            size_column_scan_ok=False,
        )

        self.assertIsNone(outcome["status"])

    def test_saves_values_typed_against_sizes_that_are_not_ticked(self):
        display_manager = FakeDisplayManager(written=2)

        self.run_auto_save(
            display_manager,
            selected_sizes=["038"],
            raw_quantities={"038": "45", "040": "35"},
        )

        plain = [call for call in display_manager.calls if call[0] == "plain"][0]
        self.assertEqual(plain[2], {"038": 45, "040": 35})

    def test_names_the_sizes_it_could_not_place(self):
        display_manager = FakeDisplayManager(written=1, skipped=["040"])

        outcome = self.run_auto_save(display_manager)

        self.assertEqual(
            outcome["status"],
            "✓ Đã tự động lưu 1 cells vào Excel - Bỏ qua 1 size: 040",
        )

    def test_reports_the_same_status_after_an_allocated_save(self):
        display_manager = FakeDisplayManager(written=8, columns_used=4)

        outcome = self.run_auto_save(
            display_manager,
            allocation_result=allocation_for({"038": 45}),
            items_per_box=20,
        )

        self.assertEqual(outcome["status"], "✓ Đã tự động lưu 8 cells vào Excel")


class TestWriteImportedQuantities(unittest.TestCase):

    def run_import(self, display_manager, **overrides):
        kwargs = {
            "excel_app": object(),
            "worksheet": object(),
            "display_manager": display_manager,
            "column": "F",
            "size_quantities": {"038": 45},
            "available_sizes": ["038", "040"],
            "allocation_result": None,
            "items_per_box": None,
        }
        kwargs.update(overrides)
        return write_imported_quantities(**kwargs)

    def test_writes_only_sizes_the_sheet_already_shows(self):
        display_manager = FakeDisplayManager(written=1)

        outcome = self.run_import(
            display_manager,
            size_quantities={"038": 45, "099": 10},
            available_sizes=["038", "040"],
        )

        self.assertEqual(outcome["selected_sizes"], ["038"])
        plain = [call for call in display_manager.calls if call[0] == "plain"][0]
        self.assertEqual(plain[1], ("038",))

    def test_never_sends_a_column_map(self):
        display_manager = FakeDisplayManager(written=1)

        self.run_import(display_manager)

        self.assertIsNone(display_manager.calls[0][3])
        self.assertIsNone(display_manager.calls[1][4])

    def test_skips_reading_current_quantities_when_allocating(self):
        display_manager = FakeDisplayManager(written=8, columns_used=4)

        self.run_import(
            display_manager,
            allocation_result=allocation_for({"038": 45}),
            items_per_box=20,
        )

        self.assertEqual([call[0] for call in display_manager.calls], ["allocated"])

    def test_reads_current_quantities_when_writing_plainly(self):
        display_manager = FakeDisplayManager(written=1)

        self.run_import(display_manager)

        self.assertEqual([call[0] for call in display_manager.calls], ["current", "plain"])

    def test_reports_the_count_and_nothing_to_show_the_user(self):
        outcome = self.run_import(FakeDisplayManager(written=3))

        self.assertEqual(outcome["written_count"], 3)
        self.assertNotIn("message", outcome)
        self.assertNotIn("status", outcome)


class TestWriteDialogQuantities(unittest.TestCase):

    def run_dialog_write(self, display_manager, **overrides):
        kwargs = {
            "excel_app": object(),
            "worksheet": object(),
            "display_manager": display_manager,
            "column": "F",
            "selected_sizes": ["038"],
            "quantities": {"038": 45},
            "allocation_result": None,
            "items_per_box": None,
            "size_column_map": None,
            "size_column_scan_ok": True,
        }
        kwargs.update(overrides)
        return write_dialog_quantities(**kwargs)

    def test_asks_for_a_size_using_the_wording_of_the_input_flow(self):
        with self.assertRaises(RpcError) as caught:
            self.run_dialog_write(FakeDisplayManager(), selected_sizes=[])

        self.assertEqual(
            caught.exception.message,
            "Vui lòng chọn ít nhất một size để nhập số lượng!",
        )

    def test_refuses_an_unread_layout_with_its_own_status(self):
        with self.assertRaises(RpcError) as caught:
            self.run_dialog_write(FakeDisplayManager(), size_column_scan_ok=False)

        self.assertEqual(caught.exception.code, "LAYOUT_NOT_SCANNED")
        self.assertEqual(caught.exception.message, LAYOUT_NOT_SCANNED_MESSAGE)

    def test_accepts_quantities_the_dialog_already_checked(self):
        outcome = self.run_dialog_write(FakeDisplayManager(written=2))

        self.assertEqual(outcome["written_count"], 2)
        self.assertEqual(
            outcome["message"],
            "Đã ghi 2 cells số lượng vào Excel!\n\n"
            "Chi tiết:\n"
            "  Size 038: 45 pcs",
        )

    def test_shows_a_size_the_user_cleared_as_deleted(self):
        outcome = self.run_dialog_write(
            FakeDisplayManager(written=1),
            selected_sizes=["038", "040"],
            quantities={"038": 45, "040": None},
        )

        self.assertIn("  Size 040: Đã xóa pcs", outcome["message"])

    def test_does_not_reject_a_cleared_size_as_a_missing_quantity(self):
        outcome = self.run_dialog_write(
            FakeDisplayManager(written=1),
            quantities={"038": None},
        )

        self.assertEqual(outcome["written_count"], 1)

    def test_uses_accented_vietnamese_like_the_main_write_path(self):
        outcome = self.run_dialog_write(FakeDisplayManager(written=2))

        self.assertNotIn("Da ghi", outcome["message"])
        self.assertIn("Đã ghi", outcome["message"])
        self.assertEqual(outcome["status"], "Đã ghi 2 cells số lượng")


if __name__ == "__main__":
    unittest.main()
