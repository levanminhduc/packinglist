import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).parent.parent))

import ui.excel_realtime_controller as controller_module
from backend.box_service import EXPORT_STEPS, BoxExportSession
from backend.rpc_server import RpcError
from ui.excel_realtime_controller import ExcelRealtimeController


class FakeBoxSheet:

    def __init__(self, name):
        self.Name = name
        self.deleted = False

    def Delete(self):
        self.deleted = True


class RecordingExportManager:

    def __init__(self, config=None, size_config=None, fail_at=None,
                 success=True, error_message="", validation=(True, 12, [])):
        self.fail_at = fail_at
        self.success = success
        self.error_message = error_message
        self.validation = validation
        self.calls = []
        self.sheets = []

    def _maybe_fail(self, step):
        if self.fail_at == step:
            raise RuntimeError(f"Excel gãy ở bước {step}")

    def step_read_box_ranges(self, worksheet, selected_sizes):
        self.calls.append(("read", tuple(selected_sizes)))
        self._maybe_fail(0)
        return {"038": [(1, 5)]}

    def step_analyze_and_build_result(self, workbook, worksheet, sizes, ranges, ipb):
        self.calls.append(("analyze", tuple(sizes), tuple(sorted(ranges)), ipb))
        self._maybe_fail(1)
        return SimpleNamespace(
            success=self.success,
            error_message=self.error_message,
            text="noi dung thung",
            box_ranges=[("038", 1, 5)],
            allocations={},
            combined_cartons=[],
            get_summary=lambda: "Đã xuất 12 thùng cho 1 size",
        )

    def create_new_sheet(self, workbook, worksheet):
        self.calls.append(("create",))
        self._maybe_fail(2)
        sheet = FakeBoxSheet(f"Box List {len(self.sheets) + 1}")
        self.sheets.append(sheet)
        return sheet

    def paste_and_format_to_excel(self, workbook, worksheet, ranges, sheet, column, row, ipb):
        self.calls.append(("paste", column, row, ipb))
        self._maybe_fail(3)
        return True

    def copy_to_clipboard(self, text):
        self.calls.append(("clipboard", text))
        return True

    def validate_box_numbers(self, sheet):
        self.calls.append(("validate", sheet.Name))
        return self.validation


class MessageRecorder:

    def __init__(self):
        self.info = []
        self.warning = []
        self.error = []

    def showinfo(self, title, message):
        self.info.append((title, message))

    def showwarning(self, title, message):
        self.warning.append((title, message))

    def showerror(self, title, message):
        self.error.append((title, message))


class FakeProgressDialog:

    def __init__(self, parent):
        self.current_step = 0
        self.steps_started = []
        self.errors = []
        self.retry_callback = None

    def start_step(self, index):
        self.current_step = index
        self.steps_started.append(index)

    def complete_step(self, index):
        pass

    def finish(self):
        pass

    def close(self):
        pass

    def show_error(self, step, message, retry, on_close=None):
        self.errors.append((step, message))
        self.retry_callback = retry


EXCEL_APP = object()
WORKSHEET = object()
WORKBOOK = object()


def build_fake_controller(checked, items_per_box=20):
    statuses = []
    scheduled = []
    fake = SimpleNamespace(
        com_manager=SimpleNamespace(
            excel_app=SimpleNamespace(ScreenUpdating=True),
            worksheet=WORKSHEET,
            workbook=WORKBOOK,
        ),
        checkboxes={
            size: SimpleNamespace(get=lambda size=size: size in checked)
            for size in ("038", "040")
        },
        config=SimpleNamespace(get_column=lambda: "F"),
        status_label=SimpleNamespace(config=lambda **kw: statuses.append(kw.get("text"))),
        root=SimpleNamespace(after=lambda delay, fn: scheduled.append(fn)),
    )
    fake.status_texts = statuses
    fake.scheduled = scheduled
    fake._extract_items_per_box = lambda: items_per_box
    return fake


def run_old_export(manager, checked, items_per_box=20):
    fake = build_fake_controller(checked, items_per_box)
    recorder = MessageRecorder()
    progress = FakeProgressDialog(None)

    with patch.object(controller_module, "messagebox", recorder), \
         patch.object(controller_module, "BoxListExportConfig", lambda: object()), \
         patch.object(controller_module, "BoxListExportManager",
                      lambda config, size_config: manager), \
         patch.object(controller_module, "BoxListExportProgressDialog",
                      lambda root: progress):
        ExcelRealtimeController._export_box_list(fake)
        for callback in fake.scheduled:
            callback()

    return recorder, fake.status_texts, progress


def run_new_export(manager, checked, items_per_box=20, start_from=0, session=None):
    session = session or BoxExportSession(
        manager=manager,
        excel_app=SimpleNamespace(ScreenUpdating=True),
        workbook=WORKBOOK,
        worksheet=WORKSHEET,
        selected_sizes=[s for s in ("038", "040") if s in checked],
        items_per_box=items_per_box,
    )
    return session, session.run(start_from=start_from)


class TestExportPathsAgree(unittest.TestCase):

    def test_both_paths_drive_excel_the_same_way(self):
        old_manager = RecordingExportManager()
        new_manager = RecordingExportManager()

        run_old_export(old_manager, {"038"})
        run_new_export(new_manager, {"038"})

        self.assertEqual(new_manager.calls, old_manager.calls)

    def test_both_paths_report_the_same_final_message(self):
        old_manager = RecordingExportManager()
        new_manager = RecordingExportManager()

        recorder, _, _ = run_old_export(old_manager, {"038"})
        _, result = run_new_export(new_manager, {"038"})

        self.assertEqual(recorder.info[-1][1], result["message"])

    def test_both_paths_set_the_same_status(self):
        old_manager = RecordingExportManager()
        new_manager = RecordingExportManager()

        _, statuses, _ = run_old_export(old_manager, {"038"})
        _, result = run_new_export(new_manager, {"038"})

        self.assertEqual(statuses[-1], result["status"])

    def test_both_paths_agree_on_a_sheet_with_missing_box_numbers(self):
        validation = (False, 40, list(range(1, 14)))
        old_manager = RecordingExportManager(validation=validation)
        new_manager = RecordingExportManager(validation=validation)

        recorder, _, _ = run_old_export(old_manager, {"038"})
        _, result = run_new_export(new_manager, {"038"})

        self.assertEqual(recorder.info[-1][1], result["message"])
        self.assertIn("+3 số khác", result["message"])

    def test_both_paths_agree_on_both_sizes_selected(self):
        old_manager = RecordingExportManager()
        new_manager = RecordingExportManager()

        run_old_export(old_manager, {"038", "040"})
        run_new_export(new_manager, {"038", "040"})

        self.assertEqual(new_manager.calls, old_manager.calls)


class TestExportRefusalsAgree(unittest.TestCase):

    def test_both_paths_refuse_an_empty_selection_with_the_same_words(self):
        old_manager = RecordingExportManager()
        new_manager = RecordingExportManager()

        recorder, _, _ = run_old_export(old_manager, set())
        with self.assertRaises(RpcError) as caught:
            run_new_export(new_manager, set())

        self.assertEqual(recorder.warning[-1][1], caught.exception.message)
        self.assertEqual(new_manager.calls, old_manager.calls)

    def test_both_paths_stop_before_creating_a_sheet_when_analysis_fails(self):
        old_manager = RecordingExportManager(success=False, error_message="Không có dải thùng")
        new_manager = RecordingExportManager(success=False, error_message="Không có dải thùng")

        recorder, _, _ = run_old_export(old_manager, {"038"})
        with self.assertRaises(RpcError) as caught:
            run_new_export(new_manager, {"038"})

        self.assertEqual(recorder.error[-1][1], caught.exception.message)
        self.assertEqual(new_manager.calls, old_manager.calls)
        self.assertNotIn(("create",), old_manager.calls)


class TestExportRetryAgrees(unittest.TestCase):

    def test_both_paths_retry_from_the_same_step(self):
        old_manager = RecordingExportManager(fail_at=2)
        new_manager = RecordingExportManager(fail_at=2)

        _, _, progress = run_old_export(old_manager, {"038"})
        with self.assertRaises(RpcError) as caught:
            run_new_export(new_manager, {"038"})

        self.assertEqual(progress.errors[-1][0], 2)
        self.assertEqual(caught.exception.step, 2)

    def test_both_paths_drop_the_half_written_sheet_and_step_back_to_its_creation(self):
        old_manager = RecordingExportManager(fail_at=3)
        new_manager = RecordingExportManager(fail_at=3)

        _, _, progress = run_old_export(old_manager, {"038"})
        with self.assertRaises(RpcError) as caught:
            run_new_export(new_manager, {"038"})

        self.assertTrue(old_manager.sheets[0].deleted)
        self.assertTrue(new_manager.sheets[0].deleted)
        self.assertEqual(caught.exception.step, 2)
        self.assertEqual(progress.errors[-1][0], 3)

    def test_resuming_finishes_the_same_excel_work_as_one_clean_run(self):
        clean_manager = RecordingExportManager()
        run_new_export(clean_manager, {"038"})

        retry_manager = RecordingExportManager(fail_at=2)
        session = BoxExportSession(
            manager=retry_manager,
            excel_app=SimpleNamespace(ScreenUpdating=True),
            workbook=WORKBOOK,
            worksheet=WORKSHEET,
            selected_sizes=["038"],
            items_per_box=20,
        )
        with self.assertRaises(RpcError):
            session.run()
        failed_attempt = list(retry_manager.calls)
        retry_manager.fail_at = None
        session.run(start_from=2)

        self.assertEqual(failed_attempt[-1], ("create",))
        self.assertEqual(retry_manager.calls[len(failed_attempt):], clean_manager.calls[2:])
        self.assertEqual(retry_manager.calls[:2], clean_manager.calls[:2])

    def test_resuming_does_not_read_or_analyse_the_sheet_again(self):
        retry_manager = RecordingExportManager(fail_at=2)
        session = BoxExportSession(
            manager=retry_manager,
            excel_app=SimpleNamespace(ScreenUpdating=True),
            workbook=WORKBOOK,
            worksheet=WORKSHEET,
            selected_sizes=["038"],
            items_per_box=20,
        )
        with self.assertRaises(RpcError):
            session.run()
        retry_manager.fail_at = None
        session.run(start_from=2)

        names = [call[0] for call in retry_manager.calls]
        self.assertEqual(names.count("read"), 1)
        self.assertEqual(names.count("analyze"), 1)


class TestExportStepsAgree(unittest.TestCase):

    def test_the_backend_step_labels_match_the_tkinter_dialog(self):
        from ui.box_list_export_progress_dialog import BoxListExportProgressDialog

        self.assertEqual(EXPORT_STEPS, BoxListExportProgressDialog.STEPS)

    def test_both_paths_walk_the_same_steps_in_the_same_order(self):
        old_manager = RecordingExportManager()
        new_manager = RecordingExportManager()

        _, _, progress = run_old_export(old_manager, {"038"})
        session = BoxExportSession(
            manager=new_manager,
            excel_app=SimpleNamespace(ScreenUpdating=True),
            workbook=WORKBOOK,
            worksheet=WORKSHEET,
            selected_sizes=["038"],
            items_per_box=20,
        )
        seen = []
        session.run(progress=lambda step, total, label: seen.append(step))

        self.assertEqual(seen, progress.steps_started)


if __name__ == "__main__":
    unittest.main()
