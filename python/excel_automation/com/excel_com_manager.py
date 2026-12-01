from typing import List, Optional, Set, Tuple
from pathlib import Path
import logging
import os
import re
import win32com.client
from win32com.client import CDispatch

from excel_automation.box.box_column_scanner import scan_box_columns
from excel_automation.com.com_state import bulk_mode, force_interactive
from excel_automation.config.size_filter_config import SizeFilterConfig
from excel_automation.template_layout import (
    BOX_START_ROW,
    BOX_END_ROW,
    CARTON_COUNT_ROW,
    DEFAULT_SCAN_END_COLUMN,
    HEADER_FIRST_ROW,
    HEADER_LAST_ROW,
    HEADER_ROWS,
    TOT_QTY_LABELS,
)
from excel_automation.sheet_utils import (
    block_values,
    column_values,
    convert_column_letter_to_index,
    convert_index_to_column_letter,
    find_last_header_column,
    get_size_sort_key,
    normalize_size_value,
    find_last_data_row,
    find_size_insert_row,
    row_values,
)

logger = logging.getLogger(__name__)

XL_TO_RIGHT = -4161
BOX_CHAIN_PATTERN = re.compile(r'^=\$?[A-Z]{1,2}\$?16\+1$', re.IGNORECASE)
SHEET_NAME_MAX_LENGTH = 31
SHEET_NAME_FORBIDDEN_CHARACTERS = ":\\/?*[]"


class InvalidSheetNameError(ValueError):
    pass


class ExcelCOMManager:
    
    def __init__(self, config: Optional[SizeFilterConfig] = None):
        self.config = config or SizeFilterConfig()
        self.excel_app: Optional[CDispatch] = None
        self.workbook: Optional[CDispatch] = None
        self.worksheet: Optional[CDispatch] = None
        self.current_file: Optional[str] = None
        self.current_sheet: Optional[str] = None
        self._sheet_names_cache: Optional[List[str]] = None
        self._sheet_count_cache: Optional[int] = None

        logger.info("Khởi tạo ExcelCOMManager")

    def _invalidate_sheet_names_cache(self) -> None:
        self._sheet_names_cache = None
        self._sheet_count_cache = None
    
    def _is_excel_alive(self) -> bool:
        if self.excel_app is None:
            return False
        try:
            _ = self.excel_app.Version
            return True
        except Exception:
            logger.warning("Excel COM reference bị stale, sẽ tạo lại")
            self.excel_app = None
            self.workbook = None
            self.worksheet = None
            return False

    def _is_workbook_alive(self) -> bool:
        if self.workbook is None:
            return False
        try:
            _ = self.workbook.Name
            return True
        except Exception:
            logger.warning("Workbook COM reference bị stale")
            self.workbook = None
            self.worksheet = None
            return False

    def _init_excel_app(self) -> None:
        try:
            self.excel_app = win32com.client.Dispatch("Excel.Application")
            self.excel_app.Visible = True
        except Exception as e:
            logger.warning(f"Lỗi khi khởi tạo Excel.Application: {e}, thử lại...")
            try:
                import pythoncom
                pythoncom.CoInitialize()
                self.excel_app = win32com.client.DispatchEx("Excel.Application")
                self.excel_app.Visible = True
            except Exception as e2:
                logger.error(f"Không thể khởi tạo Excel: {e2}")
                raise RuntimeError("Không thể mở Excel. Vui lòng kiểm tra:\n- File có tồn tại không\n- Excel có đang mở file này không\n- Bạn có quyền truy cập file không")

        self.excel_app.DisplayAlerts = False
        logger.info("Đã khởi tạo Excel Application")

    def open_excel_file(self, file_path: str) -> None:
        file_path_obj = Path(file_path)
        if not file_path_obj.exists():
            raise FileNotFoundError(f"File không tồn tại: {file_path}")

        try:
            if not self._is_excel_alive():
                self._init_excel_app()

            force_interactive(self.excel_app)

            self.workbook = None
            self.worksheet = None

            abs_path = str(file_path_obj.absolute())
            self.workbook = self._find_open_workbook(abs_path)
            if self.workbook is None:
                logger.info(f"Đang mở workbook: {abs_path}")
                self.workbook = self.excel_app.Workbooks.Open(abs_path)
            else:
                logger.info(f"Workbook đã mở sẵn trong Excel, dùng lại: {abs_path}")
            self.current_file = file_path
            self._invalidate_sheet_names_cache()

            wb_count = self.excel_app.Workbooks.Count
            active_wb = self.excel_app.ActiveWorkbook
            active_name = active_wb.Name if active_wb else "None"
            logger.info(f"Workbooks đang mở: {wb_count}, ActiveWorkbook: {active_name}, Opened: {self.workbook.Name}")

            sheet_name = self.config.get_sheet_name()
            try:
                self.worksheet = self.workbook.Sheets(sheet_name)
                self.current_sheet = sheet_name
            except Exception:
                self.worksheet = self.workbook.Sheets(1)
                self.current_sheet = self.worksheet.Name
                logger.warning(f"Sheet '{sheet_name}' không tồn tại, sử dụng sheet đầu tiên: {self.current_sheet}")

            self.workbook.Activate()
            self.worksheet.Activate()
            self.excel_app.Visible = True
            logger.info(f"Đã mở file: {file_path}, sheet: {self.current_sheet}")

        except Exception as e:
            logger.error(f"Lỗi khi mở file Excel qua COM: {e}")
            self._cleanup_on_error()
            raise RuntimeError(f"Không thể mở file Excel: {str(e)}")
    
    @staticmethod
    def _normalize_path(path: str) -> str:
        return os.path.normpath(os.path.abspath(str(path))).lower()

    def _find_open_workbook(self, abs_path: str) -> Optional[CDispatch]:
        target = self._normalize_path(abs_path)
        workbooks = self.excel_app.Workbooks
        try:
            count = int(workbooks.Count)
        except Exception as e:
            logger.warning(f"Không đếm được workbook đang mở: {e}")
            return None

        for index in range(1, count + 1):
            try:
                candidate = workbooks.Item(index)
                if self._normalize_path(candidate.FullName) == target:
                    return candidate
            except Exception as e:
                logger.debug(f"Bỏ qua workbook thứ {index}: {e}")
        return None

    def get_sheet_names(self, use_cache: bool = False) -> List[str]:
        if self.workbook is None:
            raise RuntimeError("Chưa mở workbook nào")

        if not use_cache and not self._is_workbook_alive():
            raise RuntimeError("Workbook đã bị đóng hoặc không còn tồn tại. Vui lòng mở lại file.")

        try:
            sheet_count = self.workbook.Sheets.Count

            if (use_cache and self._sheet_names_cache is not None
                    and self._sheet_count_cache == sheet_count):
                return list(self._sheet_names_cache)

            sheet_names = []
            for sheet in self.workbook.Sheets:
                if self._is_sheet_hidden(sheet):
                    logger.debug(f"Bỏ qua sheet ẩn: {sheet.Name}")
                    continue
                sheet_names.append(sheet.Name)

            self._sheet_names_cache = list(sheet_names)
            self._sheet_count_cache = sheet_count

            logger.debug(f"Lấy được {len(sheet_names)} sheets")
            return sheet_names

        except Exception as e:
            logger.error(f"Lỗi khi lấy danh sách sheets: {e}")
            raise RuntimeError(f"Không thể lấy danh sách sheets: {str(e)}")
    
    @staticmethod
    def _is_sheet_hidden(sheet: CDispatch) -> bool:
        try:
            return int(sheet.Visible) in (0, 2)
        except Exception:
            return False

    def get_sheet_count(self) -> int:
        if self.workbook is None:
            raise RuntimeError("Chưa mở workbook nào")

        if not self._is_workbook_alive():
            raise RuntimeError("Workbook đã bị đóng hoặc không còn tồn tại. Vui lòng mở lại file.")

        try:
            return self.workbook.Sheets.Count
        except Exception as e:
            logger.error(f"Lỗi khi đếm số sheets: {e}")
            raise RuntimeError(f"Không thể đếm số sheets: {str(e)}")

    def switch_sheet(self, sheet_name: str) -> None:
        if self.workbook is None:
            raise RuntimeError("Chưa mở workbook nào")
        
        try:
            self.worksheet = self.workbook.Sheets(sheet_name)
            self.worksheet.Activate()
            self.current_sheet = sheet_name
            self._invalidate_sheet_names_cache()
            logger.info(f"Đã chuyển sang sheet: {sheet_name}")
            
        except Exception as e:
            logger.error(f"Lỗi khi chuyển sheet: {e}")
            raise RuntimeError(f"Không thể chuyển sang sheet '{sheet_name}': {str(e)}")
    
    def detect_end_row(self, reference_column: Optional[str] = None) -> int:
        if self.worksheet is None:
            return self.config.get_end_row()

        col_num = convert_column_letter_to_index(reference_column or self.config.get_column())
        start_row = self.config.get_start_row()
        detected = find_last_data_row(self.worksheet, col_num, start_row)
        return detected

    def _first_box_column(self) -> int:
        return convert_column_letter_to_index(self.config.get_column()) + 1

    def _last_header_column(self) -> int:
        try:
            return find_last_header_column(self.worksheet, HEADER_ROWS)
        except RuntimeError as e:
            logger.warning(f"{e}, dùng mặc định {DEFAULT_SCAN_END_COLUMN} cột")
            return DEFAULT_SCAN_END_COLUMN

    def scan_sizes(self, column: Optional[str] = None, start_row: Optional[int] = None,
                   end_row: Optional[int] = None, fix_decimals: bool = True) -> List[str]:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

        column = column or self.config.get_column()
        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self.detect_end_row()

        try:
            col_num = convert_column_letter_to_index(column)
            range_str = f"{column}{start_row}:{column}{end_row}"
            raw_values = self.worksheet.Range(range_str).Value

            if raw_values is None:
                return []

            sizes: Set[str] = set()

            for row_offset, cell_value in enumerate(column_values(raw_values)):
                if cell_value is not None:
                    size_str = normalize_size_value(cell_value)

                    if size_str:
                        if fix_decimals:
                            actual_row = start_row + row_offset
                            self._fix_decimal_cell(actual_row, col_num, cell_value, size_str)
                        sizes.add(size_str)

            sorted_sizes = sorted(sizes, key=get_size_sort_key)
            logger.debug(f"Quét được {len(sorted_sizes)} size khác nhau trong {column}[{start_row}:{end_row}]")
            return sorted_sizes

        except Exception as e:
            logger.error(f"Lỗi khi quét sizes: {e}")
            raise RuntimeError(f"Không thể quét sizes: {str(e)}")

    def _fix_decimal_cell(self, row: int, col_num: int, original_value, normalized: str) -> None:
        """Ghi lại giá trị đã làm tròn lên vào Excel nếu cell gốc là số lẻ."""
        try:
            needs_fix = False

            if isinstance(original_value, float) and original_value != int(original_value):
                needs_fix = True
            elif isinstance(original_value, str):
                raw = original_value.strip()
                check = raw.replace(',', '.') if ',' in raw and '.' not in raw else raw
                try:
                    num = float(check)
                    if num != int(num):
                        needs_fix = True
                except (ValueError, TypeError):
                    pass

            if needs_fix:
                rounded = int(normalized)  # "008" → 8
                self.worksheet.Cells(row, col_num).Value = rounded
                logger.info(
                    f"Đã làm tròn size lẻ: {original_value} → {rounded} "
                    f"tại cell ({row}, {col_num})"
                )
        except Exception as e:
            logger.warning(f"Không thể ghi lại cell ({row}, {col_num}): {e}")
    
    def hide_rows_realtime(self, selected_sizes: List[str], column: Optional[str] = None,
                          start_row: Optional[int] = None, end_row: Optional[int] = None) -> int:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")
        
        column = column or self.config.get_column()
        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self.detect_end_row()

        try:
            with bulk_mode(self.excel_app):
                selected_set = set(selected_sizes)
                range_str = f"{column}{start_row}:{column}{end_row}"
                raw_values = self.worksheet.Range(range_str).Value

                total_rows = end_row - start_row + 1
                if raw_values is None:
                    hidden_flags = [True] * total_rows
                else:
                    hidden_flags = []
                    for cell_value in column_values(raw_values):
                        if cell_value is not None:
                            size_str = normalize_size_value(cell_value)
                            hidden_flags.append(size_str not in selected_set)
                        else:
                            hidden_flags.append(True)

                hidden_count = sum(hidden_flags)

                for flag, first_row, last_row in self._group_contiguous_flags(hidden_flags, start_row):
                    self.worksheet.Range(f"{first_row}:{last_row}").EntireRow.Hidden = flag

                logger.info(f"Đã ẩn {hidden_count} dòng real-time")
                return hidden_count

        except Exception as e:
            logger.error(f"Lỗi khi ẩn dòng: {e}")
            raise RuntimeError(f"Không thể ẩn dòng: {str(e)}")

    @staticmethod
    def _group_contiguous_flags(flags: List[bool], start_row: int) -> List[Tuple[bool, int, int]]:
        groups: List[Tuple[bool, int, int]] = []

        for offset, flag in enumerate(flags):
            row = start_row + offset
            if groups and groups[-1][0] == flag and groups[-1][2] == row - 1:
                groups[-1] = (flag, groups[-1][1], row)
            else:
                groups.append((flag, row, row))

        return groups
    
    def show_all_rows(self, start_row: Optional[int] = None, end_row: Optional[int] = None) -> None:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")
        
        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self.detect_end_row()

        try:
            with bulk_mode(self.excel_app, manual_calculation=False):
                range_str = f"{start_row}:{end_row}"
                self.worksheet.Range(range_str).EntireRow.Hidden = False

                logger.info(f"Đã hiện tất cả dòng từ {start_row} đến {end_row}")

        except Exception as e:
            logger.error(f"Lỗi khi hiện dòng: {e}")
            raise RuntimeError(f"Không thể hiện dòng: {str(e)}")
    
    def _collect_size_rows(self, col_num: int, start_row: int) -> List[Tuple[int, str]]:
        last_row = find_last_data_row(self.worksheet, col_num, start_row)
        col_letter = convert_index_to_column_letter(col_num)
        raw_values = self.worksheet.Range(f"{col_letter}{start_row}:{col_letter}{last_row}").Value

        row_sizes: List[Tuple[int, str]] = []
        for row_offset, cell_value in enumerate(column_values(raw_values)):
            size_str = normalize_size_value(cell_value)
            if size_str:
                row_sizes.append((start_row + row_offset, size_str))

        return row_sizes

    def _get_quantity_end_column(self) -> int:
        detected = self.find_total_qty_column()
        return (detected - 1) if detected else self._last_header_column()

    def _update_total_row_formulas(self, start_row: int, last_size_row: int) -> int:
        total_row = last_size_row + 1

        label_values = self.worksheet.Range(
            self.worksheet.Cells(total_row, 1),
            self.worksheet.Cells(total_row, 10)
        ).Value
        label_row = row_values(label_values)

        has_total_label = any(
            label and "tot qty" in str(label).lower()
            for label in label_row
        )

        if not has_total_label:
            logger.warning(
                f"Không tìm thấy dòng 'TOT QTY' tại dòng {total_row}, bỏ qua cập nhật công thức tổng"
            )
            return 0

        sum_pattern = re.compile(
            r'^=SUM\(\$?([A-Z]{1,2})\$?\d+:\$?([A-Z]{1,2})\$?\d+\)$',
            re.IGNORECASE
        )
        updated_count = 0

        first_col = self._first_box_column()
        formulas_raw = self.worksheet.Range(
            self.worksheet.Cells(total_row, first_col),
            self.worksheet.Cells(total_row, max(self._last_header_column(), first_col))
        ).Formula
        formula_row = row_values(formulas_raw)

        for col_offset, formula in enumerate(formula_row):
            col = first_col + col_offset
            if not isinstance(formula, str):
                continue

            match = sum_pattern.match(formula.strip())
            if not match:
                continue

            col_letter = convert_index_to_column_letter(col)
            if match.group(1).upper() != col_letter or match.group(2).upper() != col_letter:
                continue

            self.worksheet.Cells(total_row, col).Formula = (
                f"=SUM({col_letter}{start_row}:{col_letter}{last_size_row})"
            )
            updated_count += 1

        logger.info(
            f"Đã cập nhật {updated_count} công thức SUM tại dòng tổng {total_row} "
            f"(vùng {start_row}:{last_size_row})"
        )
        return updated_count

    def insert_missing_size_rows(self, sizes: List[str]) -> List[Tuple[str, int]]:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

        new_sizes = sorted(
            {normalize_size_value(s) or str(s).strip() for s in sizes if str(s).strip()},
            key=get_size_sort_key
        )
        if not new_sizes:
            return []

        column = self.config.get_column()
        col_num = convert_column_letter_to_index(column)
        start_row = self.config.get_start_row()
        inserted: List[Tuple[str, int]] = []

        try:
            with bulk_mode(self.excel_app):
                qty_end_col = self._get_quantity_end_column()
                start_letter = convert_index_to_column_letter(self._first_box_column())
                end_letter = convert_index_to_column_letter(qty_end_col)

                row_sizes = self._collect_size_rows(col_num, start_row)
                if not row_sizes:
                    raise RuntimeError(
                        f"Không tìm thấy dòng size nào trong cột {column} để làm mẫu chèn"
                    )

                for size in new_sizes:
                    if any(existing == size for _, existing in row_sizes):
                        logger.info(f"Size {size} đã tồn tại trong sheet, bỏ qua chèn")
                        continue

                    insert_row = find_size_insert_row(row_sizes, size)
                    if insert_row is None:
                        insert_row = row_sizes[-1][0] + 1

                    first_size_row = row_sizes[0][0]
                    template_row = insert_row - 1 if insert_row - 1 >= first_size_row else first_size_row

                    self.worksheet.Rows(template_row).Copy()
                    self.worksheet.Rows(insert_row).Insert(-4121)
                    if self.excel_app:
                        self.excel_app.CutCopyMode = False

                    self.worksheet.Range(
                        f"{start_letter}{insert_row}:{end_letter}{insert_row}"
                    ).ClearContents()

                    if size.isdigit():
                        self.worksheet.Cells(insert_row, col_num).Value = int(size)
                    else:
                        self.worksheet.Cells(insert_row, col_num).Value = size

                    self.worksheet.Rows(insert_row).Hidden = False

                    row_sizes = [
                        (row + 1 if row >= insert_row else row, existing)
                        for row, existing in row_sizes
                    ]
                    row_sizes.append((insert_row, size))
                    row_sizes.sort(key=lambda item: item[0])

                    inserted = [
                        (name, row + 1 if row >= insert_row else row)
                        for name, row in inserted
                    ]
                    inserted.append((size, insert_row))
                    logger.info(f"Đã chèn dòng mới cho size {size} tại dòng {insert_row}")

                if inserted:
                    last_size_row = find_last_data_row(self.worksheet, col_num, start_row)
                    self._update_total_row_formulas(start_row, last_size_row)

                    try:
                        first_row = min(row for _, row in inserted)
                        last_row = max(row for _, row in inserted)
                        self.excel_app.Goto(self.worksheet.Rows(f"{first_row}:{last_row}"), True)
                    except Exception:
                        pass

                return inserted

        except Exception as e:
            logger.error(f"Lỗi khi chèn dòng size mới: {e}")
            raise RuntimeError(f"Không thể chèn dòng size mới: {str(e)}")

    def _last_visible_sheet(self) -> CDispatch:
        last_visible = None
        for sheet in self.workbook.Sheets:
            if not self._is_sheet_hidden(sheet):
                last_visible = sheet
        if last_visible is None:
            return self.workbook.Sheets(self.workbook.Sheets.Count)
        return last_visible

    def _find_copied_sheet_name(self, existing_names: set) -> str:
        try:
            active_name = self.workbook.ActiveSheet.Name
            if active_name not in existing_names:
                return active_name
        except Exception:
            pass

        for sheet in self.workbook.Sheets:
            if sheet.Name not in existing_names:
                return sheet.Name

        raise RuntimeError("Không tìm thấy sheet vừa được copy")

    def copy_sheet(self, sheet_name: Optional[str] = None) -> str:
        if self.workbook is None:
            raise RuntimeError("Chưa mở workbook nào")

        if not self._is_workbook_alive():
            raise RuntimeError("Workbook đã bị đóng hoặc không còn tồn tại. Vui lòng mở lại file.")

        try:
            source_sheet = self.workbook.Sheets(sheet_name) if sheet_name else self.worksheet
            existing_names = {sheet.Name for sheet in self.workbook.Sheets}
            anchor_sheet = self._last_visible_sheet()
            source_sheet.Copy(None, anchor_sheet)

            new_name = self._find_copied_sheet_name(existing_names)
            self._invalidate_sheet_names_cache()

            logger.info(f"Đã copy sheet '{source_sheet.Name}' → '{new_name}' (cuối workbook)")
            return new_name

        except Exception as e:
            logger.error(f"Lỗi khi copy sheet: {e}")
            raise RuntimeError(f"Không thể copy sheet: {str(e)}")

    def _validate_new_sheet_name(self, old_name: str, new_name: Optional[str]) -> str:
        name = (new_name or "").strip()

        if not name:
            raise InvalidSheetNameError("Tên sheet không được để trống")
        if len(name) > SHEET_NAME_MAX_LENGTH:
            raise InvalidSheetNameError(
                f"Tên sheet dài {len(name)} ký tự, tối đa {SHEET_NAME_MAX_LENGTH} ký tự"
            )

        forbidden = [char for char in SHEET_NAME_FORBIDDEN_CHARACTERS if char in name]
        if forbidden:
            raise InvalidSheetNameError(
                f"Tên sheet không được chứa các ký tự: {' '.join(forbidden)}"
            )
        if name.startswith("'") or name.endswith("'"):
            raise InvalidSheetNameError(
                "Tên sheet không được bắt đầu hoặc kết thúc bằng dấu nháy đơn"
            )

        for sheet in self.workbook.Sheets:
            existing = sheet.Name.lower()
            if existing == name.lower() and existing != old_name.lower():
                raise InvalidSheetNameError(f"Sheet '{name}' đã tồn tại")

        return name

    def rename_sheet(self, old_name: str, new_name: str) -> None:
        if self.workbook is None:
            raise RuntimeError("Chưa mở workbook nào")

        new_name = self._validate_new_sheet_name(old_name, new_name)

        try:
            self.workbook.Sheets(old_name).Name = new_name
            if self.current_sheet == old_name:
                self.current_sheet = new_name
            self._invalidate_sheet_names_cache()
            logger.info(f"Đã đổi tên sheet '{old_name}' → '{new_name}'")

        except Exception as e:
            logger.error(f"Lỗi khi đổi tên sheet: {e}")
            raise RuntimeError(f"Không thể đổi tên sheet: {str(e)}")

    def ensure_box_columns(self, required_columns: int, start_row: Optional[int] = None,
                           end_row: Optional[int] = None, start_col: Optional[int] = None) -> int:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

        start_col = start_col or self._first_box_column()
        protected_col = self._detect_protected_column(start_col)
        if protected_col is None:
            logger.warning("Không nhận ra cột 'Tot QTY', bỏ qua việc chèn cột thùng")
            return 0

        available = protected_col - start_col
        missing = required_columns - available
        if missing <= 0:
            return 0

        template_col = protected_col - 1
        if template_col < start_col:
            raise RuntimeError(
                "Sheet không có cột thùng nào trước cột 'Tot QTY' để làm mẫu chèn"
            )

        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self.detect_end_row()
        chain_is_formula = self._box_start_chain_is_formula(start_col, protected_col)

        try:
            with bulk_mode(self.excel_app):
                template_letter = convert_index_to_column_letter(template_col)

                for _ in range(missing):
                    self.worksheet.Columns(template_letter).Copy()
                    self.worksheet.Columns(template_letter).Insert(XL_TO_RIGHT)
                    if self.excel_app:
                        self.excel_app.CutCopyMode = False

                last_letter = convert_index_to_column_letter(template_col + missing - 1)
                self.worksheet.Range(
                    f"{template_letter}{start_row}:{last_letter}{end_row}"
                ).ClearContents()

                if chain_is_formula:
                    self._rebuild_box_start_chain(start_col, protected_col + missing)
                else:
                    logger.warning(
                        f"Dòng {BOX_START_ROW} không phải chuỗi công thức số thùng, giữ nguyên"
                    )

                logger.info(
                    f"Đã chèn {missing} cột thùng trước cột 'Tot QTY' "
                    f"(cần {required_columns}, sheet có {available})"
                )
                return missing

        except Exception as e:
            logger.error(f"Lỗi khi chèn cột thùng: {e}")
            raise RuntimeError(f"Không thể chèn cột thùng: {str(e)}")

    def _box_start_chain_is_formula(self, start_col: int, protected_col: int) -> bool:
        for col in range(start_col + 1, protected_col):
            formula = self.worksheet.Cells(BOX_START_ROW, col).Formula
            if not isinstance(formula, str) or not BOX_CHAIN_PATTERN.match(formula.strip()):
                return False
        return True

    def _rebuild_box_start_chain(self, start_col: int, protected_col: int) -> None:
        for col in range(start_col + 1, protected_col):
            previous_letter = convert_index_to_column_letter(col - 1)
            self.worksheet.Cells(BOX_START_ROW, col).Formula = (
                f"={previous_letter}{BOX_END_ROW}+1"
            )

    def find_total_qty_column(self, start_col: Optional[int] = None) -> Optional[int]:
        return self._detect_protected_column(start_col)

    def _detect_protected_column(self, start_col: Optional[int] = None) -> Optional[int]:
        if self.worksheet is None:
            return None

        try:
            start_col = start_col or self._first_box_column()
            end_col = max(self._last_header_column(), start_col)
            start_col_letter = convert_index_to_column_letter(start_col)
            end_col_letter = convert_index_to_column_letter(end_col)

            header_range_str = f"{start_col_letter}{HEADER_FIRST_ROW}:{end_col_letter}{HEADER_LAST_ROW}"
            header_values = self.worksheet.Range(header_range_str).Value
            for row_idx, row_data in enumerate(block_values(header_values)):
                for col_idx, cell_value in enumerate(row_data):
                    if cell_value and isinstance(cell_value, str):
                        cell_lower = cell_value.strip().lower()
                        if any(label in cell_lower for label in TOT_QTY_LABELS):
                            col_num = start_col + col_idx
                            col_letter = convert_index_to_column_letter(col_num)
                            logger.info(f"Tìm thấy Tot QTY header tại {col_letter}{HEADER_FIRST_ROW + row_idx}")
                            return col_num

            start_row = self.config.get_start_row()
            formula_range_str = f"{start_col_letter}{start_row}:{end_col_letter}{start_row}"
            formulas = self.worksheet.Range(formula_range_str).Formula
            for col_idx, formula in enumerate(row_values(formulas)):
                if formula and isinstance(formula, str) and formula.upper().startswith("=SUM"):
                    col_num = start_col + col_idx
                    col_letter = convert_index_to_column_letter(col_num)
                    logger.info(f"Tìm thấy công thức SUM tại {col_letter}{start_row}")
                    return col_num

            logger.warning(f"Không tìm thấy cột protected (Tot QTY/SUM) từ cột {start_col} đến {end_col}")
            return None

        except Exception as e:
            logger.warning(f"Lỗi khi detect cột protected: {e}")
            return None

    def clear_quantity_columns(self, start_row: Optional[int] = None,
                               end_row: Optional[int] = None,
                               start_col: Optional[int] = None,
                               end_col: Optional[int] = None) -> int:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

        try:
            with bulk_mode(self.excel_app):
                start_row = start_row or self.config.get_start_row()
                end_row = end_row or self.detect_end_row()
                start_col = start_col or self._first_box_column()

                if end_col is None:
                    detected = self.find_total_qty_column(start_col)
                    if detected is None:
                        logger.warning("Không tìm thấy cột Tot QTY, không xóa số lượng")
                        return 0
                    end_col = detected - 1

                if end_col < start_col or end_row < start_row:
                    logger.info("Không có ô số lượng nào để xóa")
                    return 0

                start_col_letter = convert_index_to_column_letter(start_col)
                end_col_letter = convert_index_to_column_letter(end_col)
                range_str = f"{start_col_letter}{start_row}:{end_col_letter}{end_row}"

                self.worksheet.Range(range_str).ClearContents()

                num_rows = end_row - start_row + 1
                num_cols = end_col - start_col + 1
                cleared_estimate = num_rows * num_cols

                logger.info(f"Đã xóa số lượng ({range_str}, ~{cleared_estimate} ô)")
                return cleared_estimate

        except Exception as e:
            logger.error(f"Lỗi khi xóa số lượng: {e}")
            raise RuntimeError(f"Không thể xóa số lượng: {str(e)}")

    def _find_header_format_end_column(self, start_col: int) -> Optional[int]:
        total_qty_col = self.find_total_qty_column(start_col)
        if total_qty_col is not None:
            return total_qty_col

        box_columns = scan_box_columns(
            self.worksheet,
            start_col=start_col,
            end_col=max(self._last_header_column(), start_col),
        )
        return max(box_columns) if box_columns else None

    def format_header_row_no_decimal(self, header_row: int = CARTON_COUNT_ROW,
                                     start_col: Optional[int] = None) -> int:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

        try:
            with bulk_mode(self.excel_app, manual_calculation=False):
                start_col = start_col or self._first_box_column()
                end_col = self._find_header_format_end_column(start_col)
                if end_col is None or end_col < start_col:
                    logger.warning("Không xác định được cột nào để format header, bỏ qua")
                    return 0

                start_col_letter = convert_index_to_column_letter(start_col)
                end_col_letter = convert_index_to_column_letter(end_col)
                range_str = f"{start_col_letter}{header_row}:{end_col_letter}{header_row}"

                self.worksheet.Range(range_str).NumberFormat = "0"

                formatted_cols = end_col - start_col + 1
                logger.info(f"Đã format {range_str} về số nguyên ({formatted_cols} cột)")
                return formatted_cols

        except Exception as e:
            logger.error(f"Lỗi khi format header row: {e}")
            raise RuntimeError(f"Không thể format header row: {str(e)}")

    def _cleanup_on_error(self) -> None:
        self.workbook = None
        self.worksheet = None
        self.excel_app = None

    def detach(self, save_changes: bool = False) -> None:
        workbook = self.workbook
        self.workbook = None
        self.worksheet = None
        self.excel_app = None
        self._invalidate_sheet_names_cache()

        if workbook is None:
            logger.info("Đã detach khỏi Excel Application (Excel vẫn chạy)")
            return

        if save_changes:
            try:
                workbook.Save()
                logger.info("Đã lưu workbook")
            except Exception as e:
                logger.error(f"Lỗi khi lưu workbook lúc detach: {e}")
                raise RuntimeError(f"Không lưu được file Excel: {str(e)}")

        logger.info("Đã detach khỏi workbook (Excel vẫn mở)")

    def close(self, save_changes: bool = False) -> None:
        try:
            if self.workbook:
                self.workbook.Close(SaveChanges=save_changes)
                logger.info(f"Đã đóng workbook (save={save_changes})")
                self.workbook = None
                self.worksheet = None

            if self.excel_app:
                self.excel_app.Quit()
                logger.info("Đã thoát Excel Application")
                self.excel_app = None

        except Exception as e:
            logger.error(f"Lỗi khi đóng COM objects: {e}")
            self.workbook = None
            self.worksheet = None
            self.excel_app = None

