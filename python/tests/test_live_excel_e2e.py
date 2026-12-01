import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

PROJECT_ROOT = Path(__file__).parent.parent
SOURCE_WORKBOOK = Path(__file__).parent / "fixtures" / "6012.xlsx"


def excel_available() -> bool:
    if os.environ.get("EXCELCTL_SKIP_LIVE"):
        return False
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return False
    try:
        pythoncom.CoInitialize()
        app = win32com.client.Dispatch("Excel.Application")
        app.Quit()
        return True
    except Exception:
        return False


HAS_EXCEL = excel_available()
SKIP_REASON = "Cần Microsoft Excel; đặt EXCELCTL_SKIP_LIVE=1 để bỏ qua"


@unittest.skipUnless(HAS_EXCEL and SOURCE_WORKBOOK.exists(), SKIP_REASON)
class TestLiveWorkbook(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        import pythoncom
        pythoncom.CoInitialize()

        cls.temp_dir = Path(tempfile.mkdtemp(prefix="excelctl-e2e-"))
        cls.workbook = cls.temp_dir / "ban_sao_6012.xlsx"
        shutil.copy2(SOURCE_WORKBOOK, cls.workbook)

        from backend.excel_session import ExcelSession
        cls.session = ExcelSession()
        cls.opened = cls.session.open_file({"path": str(cls.workbook)})

    @classmethod
    def tearDownClass(cls):
        try:
            cls.session.close({"save_changes": False})
        except Exception:
            pass
        try:
            import win32com.client
            app = win32com.client.GetActiveObject("Excel.Application")
            if app.Workbooks.Count == 0:
                app.Quit()
        except Exception:
            pass
        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass
        shutil.rmtree(cls.temp_dir, ignore_errors=True)

    def test_the_original_workbook_is_never_touched(self):
        self.assertNotEqual(self.workbook.resolve(), SOURCE_WORKBOOK.resolve())
        self.assertTrue(SOURCE_WORKBOOK.exists())

    def test_opening_a_real_workbook_answers_with_plain_data(self):
        self.assertEqual(self.opened["file_name"], "ban_sao_6012.xlsx")
        self.assertGreater(len(self.opened["sheet_names"]), 0)
        self.assertIn(self.opened["current_sheet"], self.opened["sheet_names"])

    def test_the_header_reads_off_a_real_sheet(self):
        info = self.session.get_header_info({})

        self.assertEqual(info["ma_hang"], "ban_sao_6012")
        self.assertIn(info["current_sheet"], self.opened["sheet_names"])
        self.assertIsInstance(info["po"], str)
        self.assertIsInstance(info["color"], str)

    def test_scanning_sizes_off_a_real_sheet(self):
        result = self.session.scan_sizes({})

        self.assertIsInstance(result["sizes"], list)
        self.assertGreater(result["end_row"], 0)

    def test_reading_the_column_layout_off_a_real_sheet(self):
        sizes = self.session.scan_sizes({})["sizes"]

        layout = self.session.get_column_map({"available_sizes": sizes})

        self.assertIn(layout["scan_ok"], (True, False))
        self.assertIsInstance(layout["column_map"], dict)
        self.assertIsInstance(layout["status"], str)
        self.assertNotEqual(layout["status"], "")

    def test_polling_a_real_workbook_answers_both_lists_at_once(self):
        result = self.session.poll({})

        self.assertIsNotNone(result["sheet_names"])
        self.assertIsNotNone(result["sizes"])

    def test_reading_the_box_size_off_a_real_formula(self):
        result = self.session.read_items_per_box({})

        self.assertTrue(
            result["items_per_box"] is None or result["items_per_box"] > 0,
            "items_per_box phải là None hoặc số dương",
        )

    def test_switching_sheets_on_a_real_workbook(self):
        sheets = self.opened["sheet_names"]
        if len(sheets) < 2:
            self.skipTest("workbook chỉ có một sheet")

        first = self.session.switch_sheet({"sheet_name": sheets[0]})
        second = self.session.switch_sheet({"sheet_name": sheets[1]})

        self.assertEqual(first["current_sheet"], sheets[0])
        self.assertEqual(second["current_sheet"], sheets[1])
        self.session.switch_sheet({"sheet_name": sheets[0]})

    def test_hiding_and_showing_rows_on_a_real_sheet(self):
        sizes = self.session.scan_sizes({})["sizes"]
        if not sizes:
            self.skipTest("sheet chưa có size nào")

        hidden = self.session.hide_rows({"selected_sizes": sizes[:1]})
        self.session.show_all({})

        self.assertGreaterEqual(hidden["hidden_count"], 0)

    def test_detecting_duplicates_on_a_real_sheet(self):
        result = self.session.detect_duplicates({})

        self.assertIsInstance(result["duplicates"], dict)

    def test_reading_current_quantities_off_a_real_sheet(self):
        sizes = self.session.scan_sizes({})["sizes"]
        if not sizes:
            self.skipTest("sheet chưa có size nào")

        result = self.session.read_current_quantities({"selected_sizes": sizes[:2]})

        self.assertIsInstance(result["quantities"], dict)

    def test_reading_the_po_and_colour_off_a_real_sheet(self):
        po = self.session.get_current_po({})
        color = self.session.get_current_color({})

        self.assertIsInstance(po["po"], str)
        self.assertIsInstance(color["color"], str)

    def test_reading_box_ranges_off_a_real_sheet(self):
        sizes = self.session.scan_sizes({})["sizes"]
        if not sizes:
            self.skipTest("sheet chưa có size nào")

        result = self.session.read_box_ranges({"selected_sizes": sizes})

        self.assertIsInstance(result["box_ranges"], dict)

    def test_the_config_commands_work_against_a_real_session(self):
        config = self.session.get_config({})

        self.assertIn("size_filter", config)
        self.assertIsInstance(config["size_filter"]["column"], str)

    def test_detaching_leaves_the_users_excel_running(self):
        import win32com.client
        from backend.excel_session import ExcelSession

        second_copy = self.temp_dir / "ban_sao_2.xlsx"
        shutil.copy2(SOURCE_WORKBOOK, second_copy)

        session = ExcelSession()
        session.open_file({"path": str(second_copy)})
        session.detach({"save_changes": False})

        still_running = True
        try:
            win32com.client.GetActiveObject("Excel.Application")
        except Exception:
            still_running = False

        self.assertTrue(
            still_running,
            "đóng ứng dụng không được tắt Excel của người dùng",
        )

    def test_no_command_hands_back_a_com_pointer(self):
        sizes = self.session.scan_sizes({})["sizes"]

        payloads = [
            self.opened,
            self.session.get_header_info({}),
            self.session.poll({}),
            self.session.get_column_map({"available_sizes": sizes}),
            self.session.get_config({}),
        ]

        for payload in payloads:
            for value in flatten(payload):
                self.assertNotIn(
                    "CDispatch", type(value).__name__,
                    f"lệnh trả về con trỏ COM: {value!r}",
                )


def flatten(value):
    if isinstance(value, dict):
        for item in value.values():
            yield from flatten(item)
    elif isinstance(value, (list, tuple)):
        for item in value:
            yield from flatten(item)
    else:
        yield value


if __name__ == "__main__":
    unittest.main()
