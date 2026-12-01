import unittest
from unittest.mock import MagicMock, patch, PropertyMock
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.com.excel_com_manager import ExcelCOMManager


class TestNumberToColumnLetter(unittest.TestCase):

    def setUp(self):
        with patch.object(ExcelCOMManager, '__init__', lambda self, *a, **kw: None):
            self.manager = ExcelCOMManager()

    def test_single_letter_columns(self):
        self.assertEqual(self.manager._number_to_column_letter(1), "A")
        self.assertEqual(self.manager._number_to_column_letter(7), "G")
        self.assertEqual(self.manager._number_to_column_letter(26), "Z")

    def test_double_letter_columns(self):
        self.assertEqual(self.manager._number_to_column_letter(27), "AA")
        self.assertEqual(self.manager._number_to_column_letter(39), "AM")

    def test_column_letter_roundtrip(self):
        self.manager._column_letter_to_number = ExcelCOMManager._column_letter_to_number.__get__(self.manager)
        for col_num in [1, 7, 26, 27, 39]:
            letter = self.manager._number_to_column_letter(col_num)
            result = self.manager._column_letter_to_number(letter)
            self.assertEqual(result, col_num)


class TestClearQuantityColumnsBulk(unittest.TestCase):

    def setUp(self):
        with patch.object(ExcelCOMManager, '__init__', lambda self, *a, **kw: None):
            self.manager = ExcelCOMManager()
            self.manager.config = MagicMock()
            self.manager.config.get_start_row.return_value = 19
            self.manager.excel_app = MagicMock()
            self.screen_updating_mock = PropertyMock()
            type(self.manager.excel_app).ScreenUpdating = self.screen_updating_mock
            self.manager.worksheet = MagicMock()

    def test_calls_clear_contents_on_range(self):
        self.manager.clear_quantity_columns(start_row=19, end_row=59, start_col=7, end_col=39)

        self.manager.worksheet.Range.assert_called_once_with("G19:AM59")
        self.manager.worksheet.Range.return_value.ClearContents.assert_called_once()

    def test_returns_estimated_count(self):
        result = self.manager.clear_quantity_columns(start_row=19, end_row=59, start_col=7, end_col=39)

        expected = (59 - 19 + 1) * (39 - 7 + 1)
        self.assertEqual(result, expected)

    def test_screen_updating_toggled(self):
        self.manager.clear_quantity_columns(start_row=19, end_row=59, start_col=7, end_col=39)

        set_calls = [args[0] for args, kwargs in self.screen_updating_mock.call_args_list]

        self.assertIn(False, set_calls)

    def test_screen_updating_restored_on_error(self):
        self.manager.worksheet.Range.return_value.ClearContents.side_effect = Exception("COM error")

        with self.assertRaises(RuntimeError):
            self.manager.clear_quantity_columns(start_row=19, end_row=59, start_col=7, end_col=39)

        set_calls = [args[0] for args, kwargs in self.screen_updating_mock.call_args_list]
        self.assertIn(True, set_calls)

    def test_raises_if_no_worksheet(self):
        self.manager.worksheet = None
        with self.assertRaises(RuntimeError):
            self.manager.clear_quantity_columns()

    def test_uses_detected_tot_qty_column_as_end(self):
        with patch.object(self.manager, '_detect_protected_column', return_value=14):
            self.manager.clear_quantity_columns(start_row=19, end_row=59)

        self.manager.worksheet.Range.assert_called_once_with("G19:M59")
        self.manager.worksheet.Range.return_value.ClearContents.assert_called_once()

    def test_fallback_to_51_when_protected_col_not_found(self):
        with patch.object(self.manager, '_detect_protected_column', return_value=None):
            self.manager.clear_quantity_columns(start_row=19, end_row=59)

        self.manager.worksheet.Range.assert_called_once_with("G19:AY59")

    def test_explicit_end_col_skips_detect(self):
        with patch.object(self.manager, '_detect_protected_column') as mock_detect:
            self.manager.clear_quantity_columns(start_row=19, end_row=59, end_col=25)

        mock_detect.assert_not_called()
        self.manager.worksheet.Range.assert_called_once_with("G19:Y59")


class TestShowAllRowsBulk(unittest.TestCase):

    def setUp(self):
        with patch.object(ExcelCOMManager, '__init__', lambda self, *a, **kw: None):
            self.manager = ExcelCOMManager()
            self.manager.config = MagicMock()
            self.manager.config.get_start_row.return_value = 19
            self.manager.config.get_end_row.return_value = 59
            self.manager.excel_app = MagicMock()
            self.manager.worksheet = MagicMock()

    def test_unhides_entire_range(self):
        self.manager.show_all_rows(start_row=19, end_row=59)

        self.manager.worksheet.Range.assert_called_once_with("19:59")

    def test_raises_if_no_worksheet(self):
        self.manager.worksheet = None
        with self.assertRaises(RuntimeError):
            self.manager.show_all_rows()

    def test_screen_updating_restored_on_error(self):
        self.manager.worksheet.Range.side_effect = Exception("COM error")

        with self.assertRaises(RuntimeError):
            self.manager.show_all_rows(start_row=19, end_row=59)


class TestScanSizesBulk(unittest.TestCase):

    def setUp(self):
        with patch.object(ExcelCOMManager, '__init__', lambda self, *a, **kw: None):
            self.manager = ExcelCOMManager()
            self.manager.config = MagicMock()
            self.manager.config.get_column.return_value = "F"
            self.manager.config.get_start_row.return_value = 19
            self.manager.worksheet = MagicMock()

        self.manager._column_letter_to_number = ExcelCOMManager._column_letter_to_number.__get__(self.manager)

    def test_reads_range_in_single_call(self):
        self.manager.worksheet.Range.return_value.Value = (
            ("044",), ("045",), ("046",), (None,), ("044",)
        )

        with patch.object(self.manager, 'detect_end_row', return_value=23):
            result = self.manager.scan_sizes(column="F", start_row=19, end_row=23)

        self.manager.worksheet.Range.assert_called_once_with("F19:F23")

    def test_returns_unique_sorted_sizes(self):
        self.manager.worksheet.Range.return_value.Value = (
            ("046",), ("044",), ("045",), ("044",), ("046",)
        )

        with patch.object(self.manager, 'detect_end_row', return_value=23):
            result = self.manager.scan_sizes(column="F", start_row=19, end_row=23)

        self.assertEqual(result, ["044", "045", "046"])

    def test_handles_float_values(self):
        self.manager.worksheet.Range.return_value.Value = (
            (44.0,), (45.0,), (46.0,)
        )

        with patch.object(self.manager, 'detect_end_row', return_value=21):
            with patch.object(self.manager, '_fix_decimal_cell'):
                result = self.manager.scan_sizes(column="F", start_row=19, end_row=21)

        self.assertIn("044", result)
        self.assertIn("045", result)
        self.assertIn("046", result)

    def test_skips_none_values(self):
        self.manager.worksheet.Range.return_value.Value = (
            (None,), ("044",), (None,)
        )

        with patch.object(self.manager, 'detect_end_row', return_value=21):
            result = self.manager.scan_sizes(column="F", start_row=19, end_row=21)

        self.assertEqual(result, ["044"])

    def test_single_cell_returns_non_tuple(self):
        self.manager.worksheet.Range.return_value.Value = "044"

        with patch.object(self.manager, 'detect_end_row', return_value=19):
            result = self.manager.scan_sizes(column="F", start_row=19, end_row=19)

        self.assertEqual(result, ["044"])

    def test_raises_if_no_worksheet(self):
        self.manager.worksheet = None
        with self.assertRaises(RuntimeError):
            self.manager.scan_sizes()


class TestDetectProtectedColumn(unittest.TestCase):

    def setUp(self):
        with patch.object(ExcelCOMManager, '__init__', lambda self, *a, **kw: None):
            self.manager = ExcelCOMManager()
            self.manager.worksheet = MagicMock()
            self.manager.config = MagicMock()
            self.manager.config.get_start_row.return_value = 19

    def _make_header_rows(self, num_cols: int, tot_qty_col_idx: int = None, text: str = "Tot QTY"):
        rows = []
        for _ in range(5):
            row = [None] * num_cols
            rows.append(tuple(row))
        if tot_qty_col_idx is not None:
            row_list = list(rows[0])
            row_list[tot_qty_col_idx] = text
            rows[0] = tuple(row_list)
        return tuple(rows)

    def test_finds_tot_qty_at_column_14(self):
        header_data = self._make_header_rows(46, tot_qty_col_idx=7)
        self.manager.worksheet.Range.return_value.Value = header_data
        result = self.manager._detect_protected_column()
        self.assertEqual(result, 14)

    def test_finds_tot_qty_at_column_40(self):
        header_data = self._make_header_rows(46, tot_qty_col_idx=33)
        self.manager.worksheet.Range.return_value.Value = header_data
        result = self.manager._detect_protected_column()
        self.assertEqual(result, 40)

    def test_finds_total_qty_variant(self):
        header_data = self._make_header_rows(46, tot_qty_col_idx=13, text="Total QTY")
        self.manager.worksheet.Range.return_value.Value = header_data
        result = self.manager._detect_protected_column()
        self.assertEqual(result, 20)

    def test_case_insensitive(self):
        header_data = self._make_header_rows(46, tot_qty_col_idx=7, text="tot qty")
        self.manager.worksheet.Range.return_value.Value = header_data
        result = self.manager._detect_protected_column()
        self.assertEqual(result, 14)

    def test_returns_none_when_not_found(self):
        header_data = self._make_header_rows(46)
        formula_row = (tuple([None] * 46),)
        self.manager.worksheet.Range.return_value.Value = header_data
        self.manager.worksheet.Range.return_value.Formula = formula_row
        result = self.manager._detect_protected_column()
        self.assertIsNone(result)

    def test_returns_none_when_no_worksheet(self):
        self.manager.worksheet = None
        result = self.manager._detect_protected_column()
        self.assertIsNone(result)


class SpyCell:

    def __init__(self, sheet, row, column):
        self._sheet = sheet
        self._key = (row, column)

    @property
    def Formula(self):
        return self._sheet.formulas.get(self._key, "")

    @Formula.setter
    def Formula(self, value):
        self._sheet.formulas[self._key] = value
        self._sheet.written_formulas[self._key] = value


class SpyColumn:

    def __init__(self, sheet, letter):
        self._sheet = sheet
        self._letter = letter

    def Copy(self):
        self._sheet.copied.append(self._letter)

    def Insert(self, shift):
        self._sheet.inserted.append((self._letter, shift))


class SpyRange:

    def __init__(self, sheet, reference):
        self._sheet = sheet
        self._reference = reference

    def ClearContents(self):
        self._sheet.cleared.append(self._reference)


class SpyWorksheet:

    def __init__(self, formulas=None):
        self.formulas = dict(formulas or {})
        self.written_formulas = {}
        self.copied = []
        self.inserted = []
        self.cleared = []

    def Cells(self, row, column):
        return SpyCell(self, row, column)

    def Columns(self, letter):
        return SpyColumn(self, letter)

    def Range(self, reference):
        return SpyRange(self, reference)


def box_chain_formulas(first_box_col=7, last_box_col=12, row=15):
    formulas = {(row, first_box_col): 1}
    for col in range(first_box_col + 1, last_box_col + 1):
        previous = ExcelCOMManager._number_to_column_letter(None, col - 1)
        formulas[(row, col)] = f"={previous}16+1"
    return formulas


class TestEnsureBoxColumns(unittest.TestCase):

    def setUp(self):
        with patch.object(ExcelCOMManager, '__init__', lambda self, *a, **kw: None):
            self.manager = ExcelCOMManager()
            self.manager.config = MagicMock()
            self.manager.config.get_start_row.return_value = 19
            self.manager.excel_app = MagicMock()
            self.manager.worksheet = SpyWorksheet(box_chain_formulas())

    def ensure(self, required, protected=13, **kwargs):
        with patch.object(self.manager, '_detect_protected_column', return_value=protected):
            return self.manager.ensure_box_columns(
                required, start_row=19, end_row=25, **kwargs
            )

    def test_du_cot_thi_khong_dung_toi_sheet(self):
        inserted = self.ensure(required=6)

        self.assertEqual(inserted, 0)
        self.assertEqual(self.manager.worksheet.inserted, [])
        self.assertEqual(self.manager.worksheet.written_formulas, {})

    def test_thieu_mot_cot_thi_chen_tai_cot_thung_cuoi(self):
        inserted = self.ensure(required=7)

        self.assertEqual(inserted, 1)
        self.assertEqual(self.manager.worksheet.copied, ["L"])
        self.assertEqual(self.manager.worksheet.inserted, [("L", -4161)])

    def test_thieu_nhieu_cot_thi_chen_du_so_luong(self):
        inserted = self.ensure(required=9)

        self.assertEqual(inserted, 3)
        self.assertEqual(self.manager.worksheet.copied, ["L", "L", "L"])
        self.assertEqual(
            self.manager.worksheet.inserted,
            [("L", -4161), ("L", -4161), ("L", -4161)]
        )

    def test_xoa_du_lieu_cu_o_cac_cot_vua_chen(self):
        self.ensure(required=9)

        self.assertEqual(self.manager.worksheet.cleared, ["L19:N25"])

    def test_va_lai_chuoi_so_thung_o_dong_15(self):
        self.ensure(required=7)

        self.assertEqual(self.manager.worksheet.written_formulas, {
            (15, 8): "=G16+1",
            (15, 9): "=H16+1",
            (15, 10): "=I16+1",
            (15, 11): "=J16+1",
            (15, 12): "=K16+1",
            (15, 13): "=L16+1",
        })

    def test_dong_15_khong_phai_chuoi_cong_thuc_thi_khong_dung_toi(self):
        self.manager.worksheet.formulas[(15, 11)] = 42

        self.ensure(required=7)

        self.assertEqual(self.manager.worksheet.written_formulas, {})
        self.assertEqual(len(self.manager.worksheet.inserted), 1)

    def test_khong_nhan_ra_cot_tot_qty_thi_khong_chen_gi(self):
        inserted = self.ensure(required=9, protected=None)

        self.assertEqual(inserted, 0)
        self.assertEqual(self.manager.worksheet.inserted, [])

    def test_khong_co_cot_thung_de_lam_mau_thi_bao_loi(self):
        with self.assertRaises(RuntimeError):
            self.ensure(required=3, protected=7)

    def test_chua_chon_worksheet_thi_bao_loi(self):
        self.manager.worksheet = None
        with self.assertRaises(RuntimeError):
            self.manager.ensure_box_columns(7)


class FakeSheet:

    def __init__(self, name, visible=-1):
        self.Name = name
        self._visible = visible

    @property
    def Visible(self):
        if isinstance(self._visible, Exception):
            raise self._visible
        return self._visible


class FakeSheets:

    def __init__(self, sheets):
        self._sheets = sheets

    def __iter__(self):
        return iter(self._sheets)

    @property
    def Count(self):
        return len(self._sheets)


class FakeWorkbook:

    def __init__(self, sheets):
        self.Name = "6012.xlsx"
        self.Sheets = FakeSheets(sheets)


class TestGetSheetNames(unittest.TestCase):

    def _manager(self, sheets):
        with patch.object(ExcelCOMManager, '__init__', lambda self, *a, **kw: None):
            manager = ExcelCOMManager()
        manager.workbook = FakeWorkbook(sheets)
        return manager

    def test_lists_only_the_sheets_excel_shows_as_tabs(self):
        manager = self._manager([
            FakeSheet("GỐC"),
            FakeSheet("Kho", visible=0),
            FakeSheet("211"),
            FakeSheet("_meta", visible=2),
        ])

        self.assertEqual(manager.get_sheet_names(), ["GỐC", "211"])

    def test_keeps_a_sheet_whose_visibility_cannot_be_read(self):
        manager = self._manager([
            FakeSheet("GỐC"),
            FakeSheet("211", visible=OSError("không đọc được")),
        ])

        self.assertEqual(manager.get_sheet_names(), ["GỐC", "211"])


if __name__ == "__main__":
    unittest.main()
