import re
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

import excel_automation.config.path_helper as path_helper

PYTHON_ROOT = Path(__file__).parent.parent
REPO_ROOT = PYTHON_ROOT.parent
SPEC = PYTHON_ROOT / "excel_backend.spec"


class TestFrozenUserDataPath(unittest.TestCase):

    def setUp(self):
        self._app_path = path_helper._app_path
        self._user_data_path = path_helper._user_data_path
        path_helper._app_path = None
        path_helper._user_data_path = None

    def tearDown(self):
        path_helper._app_path = self._app_path
        path_helper._user_data_path = self._user_data_path
        if hasattr(sys, "frozen"):
            del sys.frozen

    def test_a_frozen_backend_keeps_using_the_shared_appdata_folder(self):
        sys.frozen = True

        user_data = path_helper.get_user_data_path()

        self.assertEqual(user_data.name, "ExcelRealtimeController")
        self.assertIn("AppData", str(user_data))

    def test_a_script_run_keeps_using_the_project_folder(self):
        user_data = path_helper.get_user_data_path()

        self.assertEqual(user_data, REPO_ROOT)


class TestBackendSpec(unittest.TestCase):

    def setUp(self):
        self.text = SPEC.read_text(encoding="utf-8")

    def test_the_backend_entry_point_is_the_sidecar_not_the_tkinter_app(self):
        self.assertIn("['backend/__main__.py']", self.text)
        self.assertNotIn("excel_realtime_controller.py", self.text)

    def test_tkinter_is_excluded(self):
        excludes = self.text.split("excludes=[", 1)[1].split("]", 1)[0]

        for banned in ("'tkinter'", "'_tkinter'", "'ui'"):
            self.assertIn(banned, excludes, f"{banned} phải nằm trong excludes")

    def test_no_tkinter_module_is_pulled_in_as_a_hidden_import(self):
        hidden = self.text.split("hiddenimports=[", 1)[1].split("] +", 1)[0]

        self.assertNotIn("tkinter", hidden)
        self.assertNotRegex(hidden, r"'ui\.")

    def test_the_ui_folder_is_not_bundled_as_data(self):
        datas = self.text.split("datas=[", 1)[1].split("]", 1)[0]

        self.assertNotIn("('ui', 'ui')", datas)

    def test_the_backend_package_is_bundled_as_data(self):
        datas = self.text.split("datas=[", 1)[1].split("]", 1)[0]

        self.assertIn("('backend', 'backend')", datas)

    def test_every_backend_module_is_declared(self):
        for module in (
            "backend.rpc_server",
            "backend.errors",
            "backend.com_worker",
            "backend.command_registry",
            "backend.excel_session",
            "backend.quantity_service",
            "backend.size_service",
            "backend.box_service",
            "backend.pdf_service",
            "backend.pdf_batch_service",
            "backend.session.core",
            "backend.session.workbook",
            "backend.session.sizes",
            "backend.session.quantity",
            "backend.session.box",
            "backend.session.pdf",
            "backend.session.config",
        ):
            self.assertIn(f"'{module}'", self.text)

    def test_leftover_tcl_and_tk_data_is_filtered_out(self):
        self.assertRegex(self.text, r"a\.datas\s*=\s*\[.*startswith\(\('tcl', 'tk', 'ui'\)\)")

    def test_the_executable_is_named_for_the_backend(self):
        self.assertIn("name='excel_backend'", self.text)


class TestBackendPackageImports(unittest.TestCase):

    def test_no_backend_module_imports_tkinter_or_ui(self):
        offenders = []
        for module in sorted((PYTHON_ROOT / "backend").rglob("*.py")):
            text = module.read_text(encoding="utf-8")
            for line in text.splitlines():
                if re.match(r"\s*(import|from)\s+(tkinter|ui)\b", line):
                    offenders.append(f"{module.name}: {line.strip()}")

        self.assertEqual(offenders, [])


if __name__ == "__main__":
    unittest.main()
