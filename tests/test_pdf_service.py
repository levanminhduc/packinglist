import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.pdf_service import IMPORT_STEPS, PdfImportSession
from backend.rpc_server import RpcError


class FakeSheetOps:

    def __init__(self, current_sizes=("038", "040"), fail_at=None):
        self.current_sizes = list(current_sizes)
        self.fail_at = fail_at
        self.calls = []
        self.po = None
        self.color = None
        self.written_quantities = None
        self.hidden = None
        self.inserted = []
        self.allocated_quantities = None
        self.items_per_box = 12
        self.ensured_sizes = None
        self.columns_to_insert = 0

    def _maybe_fail(self, step):
        if self.fail_at == step:
            raise RuntimeError(f"Excel gãy ở bước {step}")

    def scan_sizes(self):
        self.calls.append("scan")
        self._maybe_fail(3)
        return list(self.current_sizes)

    def insert_missing_size_rows(self, sizes):
        self.calls.append("insert")
        self.inserted = [(size, 19 + index) for index, size in enumerate(sizes)]
        self.current_sizes.extend(sizes)
        return list(self.inserted)

    def update_po(self, po):
        self.calls.append("po")
        self._maybe_fail(4)
        self.po = po

    def update_color(self, color):
        self.calls.append("color")
        self._maybe_fail(5)
        self.color = color

    def apply_imported_quantities(self, size_quantities):
        self.calls.append("allocate")
        self._maybe_fail(6)
        self.allocated_quantities = dict(size_quantities)
        return self.items_per_box

    def ensure_box_columns(self, selected_sizes):
        self.calls.append("ensure")
        self.ensured_sizes = list(selected_sizes)
        return self.columns_to_insert

    def write_quantities(self, size_quantities, available_sizes):
        self.calls.append("write")
        self._maybe_fail(7)
        self.written_quantities = dict(size_quantities)
        return len([s for s in size_quantities if s in available_sizes])

    def hide_rows(self, selected_sizes):
        self.calls.append("hide")
        self._maybe_fail(8)
        self.hidden = list(selected_sizes)
        return 7


def build_session(ops=None, size_quantities=None, po="PO123", color="BLACK"):
    ops = ops or FakeSheetOps()
    return PdfImportSession(
        ops=ops,
        po=po,
        color=color,
        size_quantities=size_quantities or {"038": 45, "040": 35},
    ), ops


class TestImportSteps(unittest.TestCase):

    def test_step_labels_match_the_tkinter_dialog(self):
        self.assertEqual(IMPORT_STEPS[3:], [
            "Chèn dòng size thiếu",
            "Ghi PO vào Excel",
            "Ghi Color Code vào Excel",
            "Cập nhật Sizes & Quantities",
            "Ghi Sizes & Quantities vào Excel",
            "Ẩn dòng không chọn",
            "Hoàn tất",
        ])


class TestHappyPath(unittest.TestCase):

    def setUp(self):
        self.session, self.ops = build_session()
        self.progress = []
        self.result = self.session.run(
            progress=lambda step, total, label: self.progress.append((step, label))
        )

    def test_runs_the_write_steps_in_order(self):
        self.assertEqual(
            self.ops.calls,
            ["scan", "po", "color", "allocate", "ensure", "write", "hide"]
        )

    def test_reports_progress_from_the_scan_step_onwards(self):
        self.assertEqual([step for step, _ in self.progress], [3, 4, 5, 6, 7, 8, 9])
        self.assertEqual({total for total in [len(IMPORT_STEPS)]}, {10})

    def test_writes_the_po_and_colour_it_was_given(self):
        self.assertEqual(self.ops.po, "PO123")
        self.assertEqual(self.ops.color, "BLACK")

    def test_reports_what_it_wrote_and_hid(self):
        self.assertEqual(self.result["written_count"], 2)
        self.assertEqual(self.result["hidden_count"], 7)
        self.assertEqual(self.result["inserted"], [])

    def test_final_message_lists_the_import(self):
        self.assertEqual(
            self.result["message"],
            "Đã import PO từ PDF:\n\n"
            "PO: PO123\n"
            "Color: BLACK\n"
            "Sizes: 2\n"
            "Total Qty: 80\n"
            "Đã ghi 2 cells vào Excel\n"
            "Đã ẩn 7 dòng",
        )

    def test_status_names_the_import(self):
        self.assertEqual(
            self.result["status"],
            "Import thành công: PO=PO123, Color=BLACK, 2 sizes",
        )


class TestMissingSizes(unittest.TestCase):

    def test_inserts_rows_for_sizes_the_sheet_does_not_have(self):
        ops = FakeSheetOps(current_sizes=["038"])
        session, _ = build_session(ops, size_quantities={"038": 45, "044": 20})

        result = session.run()

        self.assertEqual(result["inserted"], [["044", 19]])

    def test_says_which_rows_it_inserted(self):
        ops = FakeSheetOps(current_sizes=["038"])
        session, _ = build_session(ops, size_quantities={"038": 45, "044": 20})

        result = session.run()

        self.assertIn("Đã chèn 1 dòng mới: 044\n", result["message"])

    def test_skips_the_insert_call_when_nothing_is_missing(self):
        session, ops = build_session()

        session.run()

        self.assertNotIn("insert", ops.calls)

    def test_hides_only_the_sizes_the_sheet_ended_up_with(self):
        class StubbornSheet(FakeSheetOps):
            def insert_missing_size_rows(self, sizes):
                self.calls.append("insert")
                self.inserted = [(sizes[0], 19)]
                self.current_sizes.append(sizes[0])
                return list(self.inserted)

        ops = StubbornSheet(current_sizes=["038"])
        session, _ = build_session(
            ops, size_quantities={"038": 45, "044": 20, "046": 10}
        )

        session.run()

        self.assertEqual(ops.hidden, ["038", "044"])

    def test_writes_the_newly_inserted_size_too(self):
        ops = FakeSheetOps(current_sizes=["038"])
        session, _ = build_session(ops, size_quantities={"038": 45, "044": 20})

        result = session.run()

        self.assertEqual(result["written_count"], 2)


class TestBoxColumnsBeforeWriting(unittest.TestCase):

    def test_makes_room_for_box_columns_after_the_split_and_before_the_write(self):
        session, ops = build_session()

        session.run()

        self.assertLess(ops.calls.index("allocate"), ops.calls.index("ensure"))
        self.assertLess(ops.calls.index("ensure"), ops.calls.index("write"))

    def test_makes_room_for_exactly_the_sizes_it_will_write(self):
        ops = FakeSheetOps(current_sizes=["038"])
        session, _ = build_session(
            ops, size_quantities={"038": 45, "044": 20, "046": 10}
        )

        session.run()

        self.assertEqual(ops.ensured_sizes, ["038", "044", "046"])

    def test_reports_how_many_box_columns_it_added(self):
        ops = FakeSheetOps()
        ops.columns_to_insert = 2
        session, _ = build_session(ops)

        result = session.run()

        self.assertEqual(result["inserted_columns"], 2)
        self.assertIn("Đã chèn 2 cột thùng mới\n", result["message"])

    def test_says_nothing_about_columns_when_none_were_added(self):
        session, _ = build_session()

        result = session.run()

        self.assertEqual(result["inserted_columns"], 0)
        self.assertNotIn("cột thùng", result["message"])


class TestCartonSplitBeforeWriting(unittest.TestCase):

    def test_works_out_the_carton_split_before_it_writes(self):
        session, ops = build_session()

        session.run()

        self.assertLess(ops.calls.index("allocate"), ops.calls.index("write"))

    def test_splits_the_quantities_that_came_from_the_pdf(self):
        session, ops = build_session(size_quantities={"038": 45, "040": 35})

        session.run()

        self.assertEqual(ops.allocated_quantities, {"038": 45, "040": 35})

    def test_leaves_out_sizes_the_sheet_never_got(self):
        class StubbornSheet(FakeSheetOps):
            def insert_missing_size_rows(self, sizes):
                self.calls.append("insert")
                self.inserted = [(sizes[0], 19)]
                self.current_sizes.append(sizes[0])
                return list(self.inserted)

        ops = StubbornSheet(current_sizes=["038"])
        session, _ = build_session(
            ops, size_quantities={"038": 45, "044": 20, "046": 10}
        )

        session.run()

        self.assertEqual(ops.allocated_quantities, {"038": 45, "044": 20})

    def test_remembers_how_many_pieces_go_in_a_carton(self):
        ops = FakeSheetOps()
        ops.items_per_box = 24
        session, _ = build_session(ops)

        session.run()

        self.assertEqual(session.items_per_box, 24)


class TestFailureAndResume(unittest.TestCase):

    def test_a_failed_step_reports_where_to_resume_from(self):
        session, _ = build_session(FakeSheetOps(fail_at=4))

        with self.assertRaises(RpcError) as caught:
            session.run()

        self.assertEqual(caught.exception.code, "IMPORT_STEP_FAILED")
        self.assertEqual(caught.exception.step, 4)

    def test_resuming_skips_the_steps_that_already_succeeded(self):
        ops = FakeSheetOps(fail_at=5)
        session, _ = build_session(ops)
        with self.assertRaises(RpcError):
            session.run()

        ops.fail_at = None
        ops.calls.clear()
        session.run(start_from=5)

        self.assertEqual(ops.calls, ["color", "allocate", "ensure", "write", "hide"])

    def test_resuming_still_reports_what_the_first_pass_inserted(self):
        ops = FakeSheetOps(current_sizes=["038"], fail_at=4)
        session, _ = build_session(ops, size_quantities={"038": 45, "044": 20})
        with self.assertRaises(RpcError):
            session.run()

        ops.fail_at = None
        result = session.run(start_from=4)

        self.assertEqual(result["inserted"], [["044", 19]])

    def test_resuming_late_does_not_rewrite_the_po_and_colour(self):
        ops = FakeSheetOps(fail_at=7)
        session, _ = build_session(ops)
        with self.assertRaises(RpcError):
            session.run()

        ops.fail_at = None
        ops.calls.clear()
        session.run(start_from=7)

        self.assertEqual(ops.calls, ["write", "hide"])

    def test_resuming_does_not_insert_the_same_rows_twice(self):
        ops = FakeSheetOps(current_sizes=["038"], fail_at=4)
        session, _ = build_session(ops, size_quantities={"038": 45, "044": 20})
        with self.assertRaises(RpcError):
            session.run()

        ops.fail_at = None
        ops.calls.clear()
        session.run(start_from=4)

        self.assertNotIn("insert", ops.calls)


if __name__ == "__main__":
    unittest.main()
