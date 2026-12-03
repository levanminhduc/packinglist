import json
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.excel_session import ExcelSession
from excel_automation.config.dialog_config_manager import DialogConfigManager
from tests.test_excel_session import FakeComManager

EXCEL_PATH = "D:/du_lieu/6012.xlsx"


class SwitchTrackingManager(FakeComManager):

    def __init__(self, config=None):
        super().__init__(config)
        self.switch_calls = []
        self.fail_switch = False

    def switch_sheet(self, sheet_name):
        self.switch_calls.append(sheet_name)
        if self.fail_switch:
            raise RuntimeError("Excel từ chối đổi sheet")
        super().switch_sheet(sheet_name)


class MemoryTestCase(unittest.TestCase):

    def setUp(self):
        self._temp = TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.config_file = self.root / "dialog_config.json"
        self.dialog_config = DialogConfigManager(config_file=str(self.config_file))
        self.manager = SwitchTrackingManager()
        self.session = ExcelSession(
            manager_factory=lambda config: self.manager,
            dialog_config=self.dialog_config,
        )

    def tearDown(self):
        self._temp.cleanup()

    def reload_config(self):
        return DialogConfigManager(config_file=str(self.config_file))


class TestDialogConfigCopySource(MemoryTestCase):

    def test_returns_none_for_a_file_never_copied(self):
        self.assertIsNone(self.dialog_config.get_copy_source_sheet("D:/a/6012.xlsx"))

    def test_remembers_the_sheet_for_the_file(self):
        self.dialog_config.save_copy_source_sheet("D:/a/6012.xlsx", "GOC")

        self.assertEqual(self.dialog_config.get_copy_source_sheet("D:/a/6012.xlsx"), "GOC")

    def test_survives_recreating_the_manager_from_the_same_config_file(self):
        self.dialog_config.save_copy_source_sheet("D:/a/6012.xlsx", "GOC")

        self.assertEqual(self.reload_config().get_copy_source_sheet("D:/a/6012.xlsx"), "GOC")

    def test_treats_case_and_slash_style_as_the_same_file(self):
        self.dialog_config.save_copy_source_sheet("D:/a/6012.xlsx", "GOC")

        self.assertEqual(self.dialog_config.get_copy_source_sheet("d:\\A\\6012.XLSX"), "GOC")

    def test_keeps_each_file_apart(self):
        self.dialog_config.save_copy_source_sheet("D:/a/6012.xlsx", "GOC")
        self.dialog_config.save_copy_source_sheet("D:/a/7000.xlsx", "MAU")

        self.assertEqual(self.dialog_config.get_copy_source_sheet("D:/a/6012.xlsx"), "GOC")
        self.assertEqual(self.dialog_config.get_copy_source_sheet("D:/a/7000.xlsx"), "MAU")

    def test_overwrites_the_previous_sheet_of_the_same_file(self):
        self.dialog_config.save_copy_source_sheet("D:/a/6012.xlsx", "GOC")
        self.dialog_config.save_copy_source_sheet("D:/a/6012.xlsx", "GOC2")

        self.assertEqual(self.dialog_config.get_copy_source_sheet("D:/a/6012.xlsx"), "GOC2")

    def test_reads_an_old_config_file_that_has_no_such_key(self):
        self.config_file.write_text(
            json.dumps({"last_dirs": {}, "main_window": {"width": 700}}), encoding="utf-8"
        )

        reloaded = self.reload_config()

        self.assertIsNone(reloaded.get_copy_source_sheet("D:/a/6012.xlsx"))

    def test_saving_to_an_unwritable_config_does_not_raise(self):
        blocker = self.root / "blocker.txt"
        blocker.write_text("", encoding="utf-8")
        self.dialog_config.config_file = blocker / "dialog_config.json"

        self.dialog_config.save_copy_source_sheet("D:/a/6012.xlsx", "GOC")

    def test_reading_a_damaged_value_does_not_raise(self):
        self.dialog_config.config["copy_source_sheets"] = "hong"

        self.assertIsNone(self.dialog_config.get_copy_source_sheet("D:/a/6012.xlsx"))


class TestRememberWhenCopying(MemoryTestCase):

    def setUp(self):
        super().setUp()
        self.session.open_file({"path": EXCEL_PATH})

    def test_remembers_the_source_sheet_after_a_successful_copy(self):
        self.session.copy_sheet({"sheet_name": "GOC"})

        self.assertEqual(self.dialog_config.get_copy_source_sheet(EXCEL_PATH), "GOC")

    def test_the_memory_survives_recreating_the_config_manager(self):
        self.session.copy_sheet({"sheet_name": "GOC"})

        self.assertEqual(self.reload_config().get_copy_source_sheet(EXCEL_PATH), "GOC")

    def test_the_memory_is_found_through_another_spelling_of_the_path(self):
        self.session.copy_sheet({"sheet_name": "GOC"})

        self.assertEqual(self.dialog_config.get_copy_source_sheet("d:\\DU_LIEU\\6012.XLSX"), "GOC")

    def test_remembers_the_current_sheet_when_no_sheet_name_is_given(self):
        self.manager.current_sheet = "9013501"

        self.session.copy_sheet({})

        self.assertEqual(self.dialog_config.get_copy_source_sheet(EXCEL_PATH), "9013501")

    def test_the_copy_result_is_unchanged(self):
        result = self.session.copy_sheet({"sheet_name": "GOC"})

        self.assertEqual(result["new_sheet_name"], "GOC (2)")
        self.assertEqual(set(result), {"new_sheet_name", "sheet_names", "current_sheet"})

    def test_a_config_that_cannot_be_written_does_not_break_the_copy(self):
        blocker = self.root / "blocker.txt"
        blocker.write_text("", encoding="utf-8")
        self.dialog_config.config_file = blocker / "dialog_config.json"

        result = self.session.copy_sheet({"sheet_name": "GOC"})

        self.assertEqual(result["new_sheet_name"], "GOC (2)")
        self.assertIn("GOC (2)", result["sheet_names"])


class TestOpenFileJumpsToTheRememberedSheet(MemoryTestCase):

    def test_switches_to_the_remembered_sheet(self):
        self.dialog_config.save_copy_source_sheet(EXCEL_PATH, "9013501")

        result = self.session.open_file({"path": EXCEL_PATH})

        self.assertEqual(self.manager.switch_calls, ["9013501"])
        self.assertEqual(result["current_sheet"], "9013501")
        self.assertEqual(result["remembered_sheet"], "9013501")

    def test_does_not_copy_anything(self):
        self.dialog_config.save_copy_source_sheet(EXCEL_PATH, "9013501")

        result = self.session.open_file({"path": EXCEL_PATH})

        self.assertEqual(result["sheet_names"], ["GOC", "9013501"])

    def test_the_remembered_sheet_is_found_through_another_spelling_of_the_path(self):
        self.dialog_config.save_copy_source_sheet("d:\\DU_LIEU\\6012.XLSX", "9013501")

        result = self.session.open_file({"path": EXCEL_PATH})

        self.assertEqual(result["remembered_sheet"], "9013501")

    def test_opens_normally_when_the_remembered_sheet_is_gone(self):
        self.dialog_config.save_copy_source_sheet(EXCEL_PATH, "DA_XOA")

        result = self.session.open_file({"path": EXCEL_PATH})

        self.assertEqual(result["current_sheet"], "GOC")
        self.assertIsNone(result["remembered_sheet"])
        self.assertEqual(self.manager.switch_calls, [])

    def test_opens_normally_when_switching_to_the_remembered_sheet_fails(self):
        self.dialog_config.save_copy_source_sheet(EXCEL_PATH, "9013501")
        self.manager.fail_switch = True

        result = self.session.open_file({"path": EXCEL_PATH})

        self.assertEqual(result["file_name"], "6012.xlsx")
        self.assertEqual(result["current_sheet"], "GOC")
        self.assertIsNone(result["remembered_sheet"])

    def test_a_file_never_copied_opens_as_before(self):
        result = self.session.open_file({"path": EXCEL_PATH})

        self.assertEqual(result["current_sheet"], "GOC")
        self.assertEqual(result["sheet_names"], ["GOC", "9013501"])
        self.assertIsNone(result["remembered_sheet"])
        self.assertEqual(self.manager.switch_calls, [])

    def test_another_file_does_not_inherit_the_memory(self):
        self.dialog_config.save_copy_source_sheet(EXCEL_PATH, "9013501")

        result = self.session.open_file({"path": "D:/du_lieu/khac.xlsx"})

        self.assertIsNone(result["remembered_sheet"])
        self.assertEqual(result["current_sheet"], "GOC")


class TestRenameKeepsTheMemoryInStep(MemoryTestCase):

    def setUp(self):
        super().setUp()
        self.session.open_file({"path": EXCEL_PATH})
        self.session.copy_sheet({"sheet_name": "GOC"})

    def test_renaming_the_remembered_sheet_updates_the_memory(self):
        self.session.rename_sheet({"old_name": "GOC", "new_name": "GOC2"})

        self.assertEqual(self.dialog_config.get_copy_source_sheet(EXCEL_PATH), "GOC2")

    def test_the_updated_memory_is_persisted(self):
        self.session.rename_sheet({"old_name": "GOC", "new_name": "GOC2"})

        self.assertEqual(self.reload_config().get_copy_source_sheet(EXCEL_PATH), "GOC2")

    def test_renaming_another_sheet_leaves_the_memory_alone(self):
        self.session.rename_sheet({"old_name": "9013501", "new_name": "9013999"})

        self.assertEqual(self.dialog_config.get_copy_source_sheet(EXCEL_PATH), "GOC")

    def test_renaming_with_nothing_remembered_remembers_nothing(self):
        self.dialog_config.config["copy_source_sheets"] = {}

        self.session.rename_sheet({"old_name": "GOC", "new_name": "GOC2"})

        self.assertIsNone(self.dialog_config.get_copy_source_sheet(EXCEL_PATH))


if __name__ == "__main__":
    unittest.main()
