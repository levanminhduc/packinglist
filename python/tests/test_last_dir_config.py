import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.config.dialog_config_manager import DialogConfigManager


class TestLastDirPerKind(unittest.TestCase):

    def setUp(self):
        self._temp = TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.excel_dir = self.root / "excel"
        self.pdf_dir = self.root / "pdf"
        self.excel_dir.mkdir()
        self.pdf_dir.mkdir()

        self.config = DialogConfigManager()
        self.config.config_file = self.root / "dialog_config.json"
        self.config.config = {}

    def tearDown(self):
        self._temp.cleanup()

    def test_excel_and_pdf_keep_separate_directories(self):
        self.config.save_last_dir("excel", str(self.excel_dir))
        self.config.save_last_dir("pdf", str(self.pdf_dir))

        self.assertEqual(self.config.get_last_dir("excel"), str(self.excel_dir))
        self.assertEqual(self.config.get_last_dir("pdf"), str(self.pdf_dir))

    def test_unknown_kind_returns_none(self):
        self.assertIsNone(self.config.get_last_dir("excel"))

    def test_directory_that_no_longer_exists_is_ignored(self):
        removed = self.root / "removed"
        removed.mkdir()
        self.config.save_last_dir("excel", str(removed))
        removed.rmdir()

        self.assertIsNone(self.config.get_last_dir("excel"))

    def test_saving_a_path_that_is_not_a_directory_is_skipped(self):
        file_path = self.root / "book.xlsx"
        file_path.write_text("", encoding="utf-8")

        self.config.save_last_dir("excel", str(file_path))

        self.assertIsNone(self.config.get_last_dir("excel"))

    def test_saved_directories_survive_a_reload(self):
        self.config.save_last_dir("excel", str(self.excel_dir))

        reloaded = DialogConfigManager()
        reloaded.config_file = self.config.config_file
        reloaded._load_config()

        self.assertEqual(reloaded.get_last_dir("excel"), str(self.excel_dir))
        self.assertIsNone(reloaded.get_last_dir("pdf"))


if __name__ == "__main__":
    unittest.main()
