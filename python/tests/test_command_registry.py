import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.command_registry import (
    COMMANDS, LONG_RUNNING_METHODS, PROGRESS_METHODS, build_handlers, command_names,
)
from backend.rpc_server import DIRECT_METHODS


class SpySession:

    def __init__(self):
        self.calls = []

    def __getattr__(self, name):
        def command(params, **kwargs):
            self.calls.append((name, params, kwargs))
            return {"called": name}
        return command


class TestCommandNames(unittest.TestCase):

    def test_every_command_is_namespaced(self):
        for name in command_names():
            self.assertIn(".", name, f"lệnh '{name}' thiếu nhóm")

    def test_covers_the_command_groups_the_tabs_need(self):
        names = set(command_names())

        for expected in [
            "session.open_file", "session.switch_sheet",
            "session.reload_sheets", "session.copy_sheet", "session.rename_sheet",
            "session.prepare_copied_sheet", "session.close", "session.detach",
            "session.poll", "session.get_header_info",
            "size.scan", "size.get_column_map",
            "size.detect_duplicates", "size.delete_duplicate_rows",
            "quantity.read_items_per_box", "quantity.allocate", "quantity.auto_save",
            "box.export",
            "pdf.parse", "pdf.apply_import", "pdf.import_batch",
            "config.get", "config.set", "config.get_last_dir", "config.save_last_dir",
        ]:
            self.assertIn(expected, names)

    def test_the_batch_import_is_a_long_command_that_reports_progress(self):
        self.assertIn("pdf.import_batch", COMMANDS)
        self.assertEqual(COMMANDS["pdf.import_batch"], "import_batch")
        self.assertIn("pdf.import_batch", PROGRESS_METHODS)
        self.assertIn("pdf.import_batch", LONG_RUNNING_METHODS)

    def test_the_batch_check_is_a_long_command_without_progress(self):
        self.assertEqual(COMMANDS["pdf.check_batch"], "check_batch")
        self.assertIn("pdf.check_batch", LONG_RUNNING_METHODS)
        self.assertNotIn("pdf.check_batch", PROGRESS_METHODS)

    def test_the_batch_import_is_handed_the_progress_channel(self):
        spy = SpySession()

        def progress(step, total, label):
            pass

        build_handlers(spy)["pdf.import_batch"]({}, progress)

        self.assertEqual(spy.calls[0][0], "import_batch")
        self.assertEqual(spy.calls[0][2], {"progress": progress})

    def test_the_commands_nobody_calls_are_gone(self):
        names = set(command_names())

        for removed in [
            "session.get_sheet_names", "size.hide_rows", "size.show_all",
            "size.insert_missing_rows", "quantity.read_current", "quantity.validate",
            "quantity.write", "quantity.write_dialog", "quantity.read_total_qty",
            "quantity.compute_summary", "po.get_current", "po.update", "po.validate",
            "color.get_current", "color.update", "color.validate", "box.read_ranges",
            "pdf.extract_text", "pdf.check_ocr", "config.get_dialog_geometry",
            "config.save_dialog_geometry",
        ]:
            self.assertNotIn(removed, names)

    def test_no_command_collides_with_a_sidecar_method(self):
        self.assertEqual(set(command_names()) & DIRECT_METHODS, set())


class TestHandlerWiring(unittest.TestCase):

    def setUp(self):
        self.session = SpySession()
        self.handlers = build_handlers(self.session)

    def test_a_command_reaches_the_session_method_behind_it(self):
        self.handlers["size.get_column_map"]({"available_sizes": ["038"]}, lambda *a: None)

        self.assertEqual(self.session.calls[0][0], "get_column_map")
        self.assertEqual(self.session.calls[0][1], {"available_sizes": ["038"]})

    def test_an_ordinary_command_is_not_handed_a_progress_channel(self):
        self.handlers["size.get_column_map"]({}, lambda *a: None)

        self.assertEqual(self.session.calls[0][2], {})

    def test_a_long_command_is_handed_the_progress_channel(self):
        def progress(step, total, label):
            pass

        self.handlers["box.export"]({}, progress)

        self.assertEqual(self.session.calls[0][2], {"progress": progress})

    def test_every_progress_method_is_a_real_command(self):
        self.assertTrue(PROGRESS_METHODS.issubset(set(command_names())))

    def test_the_sidecar_methods_are_still_answered(self):
        self.assertEqual(self.handlers["sidecar.ping"]({}, None), "pong")

    def test_shutdown_lets_go_of_the_workbook_without_quitting_excel(self):
        self.handlers["sidecar.shutdown"]({}, None)

        self.assertEqual(self.session.calls[-1][0], "detach")

    def test_shutdown_never_closes_excel_behind_the_users_back(self):
        self.handlers["sidecar.shutdown"]({}, None)

        self.assertNotIn("close", [name for name, _, _ in self.session.calls])

    def test_shutdown_passes_the_users_save_choice_through(self):
        self.handlers["sidecar.shutdown"]({"save_changes": True}, None)

        self.assertEqual(self.session.calls[-1][1], {"save_changes": True})

    def test_shutdown_runs_on_the_com_thread_because_it_closes_excel(self):
        self.assertNotIn("sidecar.shutdown", DIRECT_METHODS)

    def test_shutdown_still_answers_when_excel_refuses_to_close(self):
        session = SpySession()
        session.close = lambda params: (_ for _ in ()).throw(OSError("Excel treo"))

        result = build_handlers(session)["sidecar.shutdown"]({}, None)

        self.assertEqual(result["shutdown"], True)


if __name__ == "__main__":
    unittest.main()
