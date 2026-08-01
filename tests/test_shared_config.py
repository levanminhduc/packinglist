import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

import excel_automation.path_helper as path_helper
from excel_automation.dialog_config_manager import DialogConfigManager
from excel_automation.size_filter_config import SizeFilterConfig

PROJECT_ROOT = Path(__file__).parent.parent


class TestSharedConfigLocation(unittest.TestCase):

    def setUp(self):
        self._app_path = path_helper._app_path
        self._user_data_path = path_helper._user_data_path

    def tearDown(self):
        path_helper._app_path = self._app_path
        path_helper._user_data_path = self._user_data_path
        if hasattr(sys, "frozen"):
            del sys.frozen

    def _config_root(self, frozen):
        path_helper._app_path = None
        path_helper._user_data_path = None
        if frozen:
            sys.frozen = True
        elif hasattr(sys, "frozen"):
            del sys.frozen
        return path_helper.get_config_path("data/template_configs/size_filter_config.json")

    def test_both_apps_read_the_same_size_filter_config_file(self):
        frozen_path = self._config_root(frozen=True)
        script_path = self._config_root(frozen=False)

        self.assertEqual(frozen_path.name, script_path.name)
        self.assertEqual(
            frozen_path.parent.relative_to(frozen_path.parents[2]),
            script_path.parent.relative_to(script_path.parents[2]),
        )

    def test_the_packaged_apps_share_one_appdata_folder(self):
        frozen_path = self._config_root(frozen=True)

        self.assertIn("ExcelRealtimeController", str(frozen_path))
        self.assertTrue(str(frozen_path).endswith("size_filter_config.json"))


class TestConfigManagersAgreeOnPaths(unittest.TestCase):

    def test_the_size_filter_config_lives_where_the_backend_looks(self):
        config = SizeFilterConfig()

        self.assertTrue(str(config.config_file).endswith("size_filter_config.json"))

    def test_the_dialog_config_lives_where_the_backend_looks(self):
        config = DialogConfigManager()

        self.assertTrue(str(config.config_file).endswith("dialog_config.json"))

    def test_reading_the_config_twice_gives_the_same_values(self):
        first = SizeFilterConfig()
        second = SizeFilterConfig()

        self.assertEqual(first.get_column(), second.get_column())
        self.assertEqual(first.get_start_row(), second.get_start_row())
        self.assertEqual(first.get_end_row(), second.get_end_row())


class TestViewerSurvivesTheRetirement(unittest.TestCase):

    def test_the_viewer_entry_point_is_still_present(self):
        self.assertTrue((PROJECT_ROOT / "excel_viewer.py").exists())
        self.assertTrue((PROJECT_ROOT / "ui" / "excel_viewer_window.py").exists())

    def test_the_backend_does_not_depend_on_the_tkinter_app(self):
        backend_files = list((PROJECT_ROOT / "backend").glob("*.py"))

        self.assertGreater(len(backend_files), 0)
        for path in backend_files:
            text = path.read_text(encoding="utf-8")
            self.assertNotIn("import tkinter", text)
            self.assertNotIn("from ui", text)

    def test_the_tkinter_controller_is_gone(self):
        self.assertFalse((PROJECT_ROOT / "excel_realtime_controller.py").exists())
        self.assertFalse((PROJECT_ROOT / "ui" / "excel_realtime_controller.py").exists())

    def test_the_viewer_no_longer_reaches_for_the_retired_app(self):
        text = (PROJECT_ROOT / "ui" / "excel_viewer_window.py").read_text(encoding="utf-8")

        self.assertNotIn("excel_realtime_controller.py", text)
        self.assertIn("ExcelRealtimeController.exe", text)

    def test_the_ui_package_still_imports_without_the_retired_app(self):
        import importlib
        import ui

        importlib.reload(ui)
        self.assertTrue(hasattr(ui, "UIConfig"))


if __name__ == "__main__":
    unittest.main()
