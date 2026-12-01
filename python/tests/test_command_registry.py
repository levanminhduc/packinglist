import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.command_registry import PROGRESS_METHODS, build_handlers, command_names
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
            "session.open_file", "session.get_sheet_names", "session.switch_sheet",
            "session.reload_sheets", "session.copy_sheet", "session.rename_sheet",
            "session.close", "session.poll", "session.get_header_info",
            "size.scan", "size.get_column_map", "size.hide_rows", "size.show_all",
            "size.detect_duplicates", "size.delete_duplicate_rows",
            "size.insert_missing_rows",
            "quantity.read_current", "quantity.validate", "quantity.write",
            "quantity.read_items_per_box", "quantity.read_total_qty",
            "quantity.compute_summary", "quantity.allocate",
            "quantity.auto_save", "quantity.write_dialog",
            "po.get_current", "po.update", "po.validate",
            "color.get_current", "color.update", "color.validate",
            "box.read_ranges", "box.export",
            "pdf.parse", "pdf.extract_text", "pdf.check_ocr", "pdf.apply_import",
            "config.get", "config.set",
        ]:
            self.assertIn(expected, names)

    def test_no_command_collides_with_a_sidecar_method(self):
        self.assertEqual(set(command_names()) & DIRECT_METHODS, set())


class TestHandlerWiring(unittest.TestCase):

    def setUp(self):
        self.session = SpySession()
        self.handlers = build_handlers(self.session)

    def test_a_command_reaches_the_session_method_behind_it(self):
        self.handlers["size.hide_rows"]({"selected_sizes": ["038"]}, lambda *a: None)

        self.assertEqual(self.session.calls[0][0], "hide_rows")
        self.assertEqual(self.session.calls[0][1], {"selected_sizes": ["038"]})

    def test_an_ordinary_command_is_not_handed_a_progress_channel(self):
        self.handlers["size.hide_rows"]({}, lambda *a: None)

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

        self.assertEqual(result, {"shutdown": True})


if __name__ == "__main__":
    unittest.main()
