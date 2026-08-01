import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.box_service import EXPORT_STEPS, BoxExportSession
from backend.rpc_server import RpcError


class FakeExcelApp:

    def __init__(self):
        self.screen_updating_history = []

    def __setattr__(self, name, value):
        if name == "ScreenUpdating":
            self.screen_updating_history.append(value)
        else:
            super().__setattr__(name, value)


class FakeSheet:

    def __init__(self, name="Box List"):
        self.Name = name
        self.deleted = False

    def Delete(self):
        self.deleted = True


class FakeResult:

    def __init__(self, success=True, error_message="", text="noi dung thung"):
        self.success = success
        self.error_message = error_message
        self.text = text
        self.box_ranges = [("038", 1, 5)]

    def get_summary(self):
        return "Đã xuất 12 thùng cho 2 size"


class FakeExportManager:

    def __init__(self, fail_at=None, result=None, paste_ok=True, validation=(True, 12, [])):
        self.fail_at = fail_at
        self.result = result or FakeResult()
        self.paste_ok = paste_ok
        self.validation = validation
        self.calls = []
        self.sheets = []

    def _maybe_fail(self, step):
        if self.fail_at == step:
            raise RuntimeError(f"Excel gãy ở bước {step}")

    def step_read_box_ranges(self, worksheet, selected_sizes):
        self.calls.append("read")
        self._maybe_fail(0)
        return {"038": [(1, 5)]}

    def step_analyze_and_build_result(
        self, workbook, worksheet, selected_sizes, box_ranges_dict, items_per_box
    ):
        self.calls.append("analyze")
        self._maybe_fail(1)
        return self.result

    def create_new_sheet(self, workbook, worksheet):
        self.calls.append("create")
        self._maybe_fail(2)
        sheet = FakeSheet(f"Box List {len(self.sheets) + 1}")
        self.sheets.append(sheet)
        return sheet

    def paste_and_format_to_excel(
        self, workbook, worksheet, box_ranges, new_sheet, column, start_row, items_per_box
    ):
        self.calls.append("paste")
        self._maybe_fail(3)
        return self.paste_ok

    def copy_to_clipboard(self, text):
        self.calls.append("clipboard")
        self._maybe_fail(4)
        return True

    def validate_box_numbers(self, new_sheet):
        self.calls.append("validate")
        self._maybe_fail(5)
        return self.validation


def build_session(manager, excel_app=None, selected_sizes=None, items_per_box=20):
    return BoxExportSession(
        manager=manager,
        excel_app=excel_app or FakeExcelApp(),
        workbook=object(),
        worksheet=object(),
        selected_sizes=selected_sizes if selected_sizes is not None else ["038", "040"],
        items_per_box=items_per_box,
    )


class TestExportSteps(unittest.TestCase):

    def test_step_labels_match_the_tkinter_dialog(self):
        self.assertEqual(EXPORT_STEPS, [
            "Đọc dữ liệu thùng từ Excel",
            "Phân tích & gộp sizes",
            "Tạo sheet mới",
            "Ghi danh sách thùng vào sheet",
            "Copy vào clipboard",
            "Hoàn tất",
        ])


class TestHappyPath(unittest.TestCase):

    def setUp(self):
        self.manager = FakeExportManager()
        self.excel_app = FakeExcelApp()
        self.session = build_session(self.manager, self.excel_app)
        self.progress = []
        self.result = self.session.run(
            progress=lambda step, total, label: self.progress.append((step, total, label))
        )

    def test_runs_every_step_in_order(self):
        self.assertEqual(
            self.manager.calls,
            ["read", "analyze", "create", "paste", "clipboard", "validate"],
        )

    def test_reports_progress_for_all_six_steps(self):
        self.assertEqual([step for step, _, _ in self.progress], [0, 1, 2, 3, 4, 5])
        self.assertEqual({total for _, total, _ in self.progress}, {6})
        self.assertEqual(self.progress[0][2], "Đọc dữ liệu thùng từ Excel")
        self.assertEqual(self.progress[-1][2], "Hoàn tất")

    def test_turns_screen_updating_off_then_back_on(self):
        self.assertEqual(self.excel_app.screen_updating_history, [False, True])

    def test_reports_the_summary_as_status(self):
        self.assertEqual(self.result["status"], "Đã xuất 12 thùng cho 2 size")

    def test_final_message_names_the_new_sheet_and_confirms_the_count(self):
        self.assertEqual(
            self.result["message"],
            "Đã xuất 12 thùng cho 2 size\n\n"
            "Danh sách thùng đã được xuất vào sheet mới: Box List 1\n"
            "Tất cả nội dung đã được căn giữa tự động.\n\n"
            "✅ Xuất đủ 12 Thùng (1-12)",
        )
        self.assertEqual(self.result["sheet_name"], "Box List 1")


class TestValidationMessage(unittest.TestCase):

    def _message_for(self, validation):
        manager = FakeExportManager(validation=validation)
        return build_session(manager).run()["message"]

    def test_lists_the_missing_box_numbers(self):
        message = self._message_for((False, 12, [4, 7]))

        self.assertTrue(message.endswith("⚠ Thiếu 2 thùng: 4, 7"))

    def test_truncates_after_ten_missing_numbers(self):
        message = self._message_for((False, 40, list(range(1, 14))))

        self.assertTrue(message.endswith(
            "⚠ Thiếu 13 thùng: 1, 2, 3, 4, 5, 6, 7, 8, 9, 10... (+3 số khác)"
        ))

    def test_says_nothing_when_no_box_number_was_found(self):
        message = self._message_for((False, 0, []))

        self.assertTrue(message.endswith(
            "Tất cả nội dung đã được căn giữa tự động.\n\n"
        ))


class TestGuardsAndFailures(unittest.TestCase):

    def test_refuses_when_no_size_is_selected(self):
        session = build_session(FakeExportManager(), selected_sizes=[])

        with self.assertRaises(RpcError) as caught:
            session.run()

        self.assertEqual(caught.exception.code, "NO_SIZE_SELECTED")
        self.assertEqual(
            caught.exception.message,
            "Vui lòng chọn ít nhất một size để xuất danh sách thùng!",
        )

    def test_an_unsuccessful_analysis_is_not_offered_for_retry(self):
        manager = FakeExportManager(
            result=FakeResult(success=False, error_message="Không tìm thấy dải thùng")
        )
        session = build_session(manager)

        with self.assertRaises(RpcError) as caught:
            session.run()

        self.assertEqual(caught.exception.code, "EXPORT_FAILED")
        self.assertEqual(
            caught.exception.message,
            "Không thể xuất danh sách thùng:\n\nKhông tìm thấy dải thùng",
        )
        self.assertIsNone(caught.exception.step)

    def test_an_unsuccessful_analysis_stops_before_creating_a_sheet(self):
        manager = FakeExportManager(result=FakeResult(success=False, error_message="hỏng"))
        excel_app = FakeExcelApp()

        with self.assertRaises(RpcError):
            build_session(manager, excel_app).run()

        self.assertNotIn("create", manager.calls)
        self.assertEqual(excel_app.screen_updating_history, [False, True])

    def test_a_refused_paste_is_reported_as_a_step_failure(self):
        session = build_session(FakeExportManager(paste_ok=False))

        with self.assertRaises(RpcError) as caught:
            session.run()

        self.assertIn("Không thể ghi dữ liệu vào sheet mới", caught.exception.message)

    def test_a_failure_carries_the_step_to_retry_from(self):
        session = build_session(FakeExportManager(fail_at=1))

        with self.assertRaises(RpcError) as caught:
            session.run()

        self.assertEqual(caught.exception.code, "EXPORT_STEP_FAILED")
        self.assertEqual(caught.exception.step, 1)

    def test_a_failure_restores_screen_updating(self):
        excel_app = FakeExcelApp()

        with self.assertRaises(RpcError):
            build_session(FakeExportManager(fail_at=1), excel_app).run()

        self.assertEqual(excel_app.screen_updating_history, [False, True])

    def test_a_failed_paste_drops_the_half_written_sheet_and_retries_from_its_creation(self):
        manager = FakeExportManager(fail_at=3)
        session = build_session(manager)

        with self.assertRaises(RpcError) as caught:
            session.run()

        self.assertEqual(caught.exception.step, 2)
        self.assertTrue(manager.sheets[0].deleted)

    def test_a_sheet_that_cannot_be_deleted_still_reports_the_failure(self):
        manager = FakeExportManager(fail_at=3)
        session = build_session(manager)
        original_create = manager.create_new_sheet

        def create_undeletable(workbook, worksheet):
            sheet = original_create(workbook, worksheet)
            sheet.Delete = lambda: (_ for _ in ()).throw(RuntimeError("sheet bị khoá"))
            return sheet

        manager.create_new_sheet = create_undeletable

        with self.assertRaises(RpcError) as caught:
            session.run()

        self.assertEqual(caught.exception.step, 2)


class TestResume(unittest.TestCase):

    def test_resuming_skips_the_steps_that_already_succeeded(self):
        manager = FakeExportManager(fail_at=2)
        session = build_session(manager)

        with self.assertRaises(RpcError) as caught:
            session.run()
        self.assertEqual(caught.exception.step, 2)

        manager.fail_at = None
        manager.calls.clear()
        result = session.run(start_from=2)

        self.assertEqual(manager.calls, ["create", "paste", "clipboard", "validate"])
        self.assertEqual(result["status"], "Đã xuất 12 thùng cho 2 size")

    def test_resuming_reuses_the_ranges_read_before_the_failure(self):
        manager = FakeExportManager(fail_at=2)
        session = build_session(manager)

        with self.assertRaises(RpcError):
            session.run()

        manager.fail_at = None
        session.run(start_from=2)

        self.assertEqual(manager.calls.count("read"), 1)
        self.assertEqual(manager.calls.count("analyze"), 1)

    def test_resuming_after_a_failed_paste_makes_a_fresh_sheet(self):
        manager = FakeExportManager(fail_at=3)
        session = build_session(manager)

        with self.assertRaises(RpcError):
            session.run()

        manager.fail_at = None
        result = session.run(start_from=2)

        self.assertEqual(len(manager.sheets), 2)
        self.assertEqual(result["sheet_name"], "Box List 2")

    def test_resuming_reports_progress_only_from_the_resumed_step(self):
        manager = FakeExportManager(fail_at=2)
        session = build_session(manager)

        with self.assertRaises(RpcError):
            session.run()

        manager.fail_at = None
        progress = []
        session.run(start_from=2, progress=lambda s, t, l: progress.append(s))

        self.assertEqual(progress, [2, 3, 4, 5])


if __name__ == "__main__":
    unittest.main()
