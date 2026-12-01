from typing import List, Optional, Set, Tuple
from pathlib import Path
import logging
import re
import win32com.client
from win32com.client import CDispatch

from excel_automation.com.com_state import bulk_mode, force_interactive
from excel_automation.config.size_filter_config import SizeFilterConfig
from excel_automation.sheet_utils import (
    get_size_sort_key,
    normalize_size_value,
    find_last_data_row,
    find_size_insert_row
)

logger = logging.getLogger(__name__)

XL_TO_RIGHT = -4161
BOX_START_ROW = 15
BOX_END_ROW = 16
BOX_CHAIN_PATTERN = re.compile(r'^=\$?[A-Z]{1,2}\$?16\+1$', re.IGNORECASE)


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

            if self.workbook is not None:
                try:
                    self.workbook.Close(SaveChanges=False)
                    logger.info("Đã đóng workbook cũ trước khi mở file mới")
                except Exception:
                    pass
                self.workbook = None
                self.worksheet = None

            abs_path = str(file_path_obj.absolute())
            logger.info(f"Đang mở workbook: {abs_path}")
            self.workbook = self.excel_app.Workbooks.Open(abs_path)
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
    
    def detect_end_row(self, reference_column: str = 'A') -> int:
        """Tự nhận diện dòng cuối cùng có dữ liệu trong worksheet."""
        if self.worksheet is None:
            return self.config.get_end_row()

        col_num = self._column_letter_to_number(reference_column)
        start_row = self.config.get_start_row()
        detected = find_last_data_row(self.worksheet, col_num, start_row)
        return detected

    def scan_sizes(self, column: Optional[str] = None, start_row: Optional[int] = None,
                   end_row: Optional[int] = None, fix_decimals: bool = True) -> List[str]:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

        column = column or self.config.get_column()
        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self.detect_end_row()

        try:
            col_num = self._column_letter_to_number(column)
            range_str = f"{column}{start_row}:{column}{end_row}"
            raw_values = self.worksheet.Range(range_str).Value

            if raw_values is None:
                return []

            if not isinstance(raw_values, tuple):
                raw_values = ((raw_values,),)

            sizes: Set[str] = set()

            for row_offset, row_tuple in enumerate(raw_values):
                cell_value = row_tuple[0] if isinstance(row_tuple, tuple) else row_tuple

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
                    if not isinstance(raw_values, tuple):
                        raw_values = ((raw_values,),)

                    hidden_flags = []
                    for row_tuple in raw_values:
                        cell_value = row_tuple[0] if isinstance(row_tuple, tuple) else row_tuple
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
        col_letter = self._number_to_column_letter(col_num)
        raw_values = self.worksheet.Range(f"{col_letter}{start_row}:{col_letter}{last_row}").Value

        if raw_values is None:
            return []

        if not isinstance(raw_values, tuple):
            raw_values = ((raw_values,),)

        row_sizes: List[Tuple[int, str]] = []
        for row_offset, row_tuple in enumerate(raw_values):
            cell_value = row_tuple[0] if isinstance(row_tuple, tuple) else row_tuple
            size_str = normalize_size_value(cell_value)
            if size_str:
                row_sizes.append((start_row + row_offset, size_str))

        return row_sizes

    def _get_quantity_end_column(self) -> int:
        detected = self._detect_protected_column(7)
        return (detected - 1) if detected else 51

    def _update_total_row_formulas(self, start_row: int, last_size_row: int) -> int:
        total_row = last_size_row + 1

        label_values = self.worksheet.Range(
            self.worksheet.Cells(total_row, 1),
            self.worksheet.Cells(total_row, 10)
        ).Value
        label_row = label_values[0] if isinstance(label_values, tuple) else (label_values,)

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

        formulas_raw = self.worksheet.Range(
            self.worksheet.Cells(total_row, 7),
            self.worksheet.Cells(total_row, 59)
        ).Formula
        formula_row = formulas_raw[0] if isinstance(formulas_raw, tuple) else (formulas_raw,)

        for col_offset, formula in enumerate(formula_row):
            col = 7 + col_offset
            if not isinstance(formula, str):
                continue

            match = sum_pattern.match(formula.strip())
            if not match:
                continue

            col_letter = self._number_to_column_letter(col)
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
        col_num = self._column_letter_to_number(column)
        start_row = self.config.get_start_row()
        inserted: List[Tuple[str, int]] = []

        try:
            with bulk_mode(self.excel_app):
                qty_end_col = self._get_quantity_end_column()
                start_letter = self._number_to_column_letter(7)
                end_letter = self._number_to_column_letter(qty_end_col)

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

    def rename_sheet(self, old_name: str, new_name: str) -> None:
        if self.workbook is None:
            raise RuntimeError("Chưa mở workbook nào")

        if not new_name or not new_name.strip():
            raise ValueError("Tên sheet không được rỗng")

        new_name = new_name.strip()

        for sheet in self.workbook.Sheets:
            if sheet.Name.lower() == new_name.lower():
                raise ValueError(f"Sheet '{new_name}' đã tồn tại")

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
                           end_row: Optional[int] = None, start_col: int = 7) -> int:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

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
                template_letter = self._number_to_column_letter(template_col)

                for _ in range(missing):
                    self.worksheet.Columns(template_letter).Copy()
                    self.worksheet.Columns(template_letter).Insert(XL_TO_RIGHT)
                    if self.excel_app:
                        self.excel_app.CutCopyMode = False

                last_letter = self._number_to_column_letter(template_col + missing - 1)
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
            previous_letter = self._number_to_column_letter(col - 1)
            self.worksheet.Cells(BOX_START_ROW, col).Formula = (
                f"={previous_letter}{BOX_END_ROW}+1"
            )

    def _detect_protected_column(self, start_col: int = 7, max_col: int = 52) -> Optional[int]:
        if self.worksheet is None:
            return None

        try:
            start_col_letter = self._number_to_column_letter(start_col)
            max_col_letter = self._number_to_column_letter(max_col)

            header_range_str = f"{start_col_letter}14:{max_col_letter}18"
            header_values = self.worksheet.Range(header_range_str).Value
            if header_values:
                for row_idx, row_data in enumerate(header_values):
                    if row_data:
                        for col_idx, cell_value in enumerate(row_data):
                            if cell_value and isinstance(cell_value, str):
                                cell_lower = cell_value.strip().lower()
                                if "tot qty" in cell_lower or "total qty" in cell_lower:
                                    col_num = start_col + col_idx
                                    col_letter = self._number_to_column_letter(col_num)
                                    logger.info(f"Tìm thấy Tot QTY header tại {col_letter}{14 + row_idx}")
                                    return col_num

            start_row = self.config.get_start_row()
            formula_range_str = f"{start_col_letter}{start_row}:{max_col_letter}{start_row}"
            formula_range = self.worksheet.Range(formula_range_str)
            formulas = formula_range.Formula
            if formulas:
                row_formulas = formulas[0] if isinstance(formulas[0], tuple) else (formulas,)
                for col_idx, formula in enumerate(row_formulas):
                    if formula and isinstance(formula, str) and formula.upper().startswith("=SUM"):
                        col_num = start_col + col_idx
                        col_letter = self._number_to_column_letter(col_num)
                        logger.info(f"Tìm thấy công thức SUM tại {col_letter}{start_row}")
                        return col_num

            logger.warning(f"Không tìm thấy cột protected (Tot QTY/SUM) từ cột {start_col} đến {max_col}")
            return None

        except Exception as e:
            logger.warning(f"Lỗi khi detect cột protected: {e}")
            return None

    def clear_quantity_columns(self, start_row: Optional[int] = None,
                               end_row: Optional[int] = None,
                               start_col: int = 7,
                               end_col: Optional[int] = None) -> int:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

        try:
            if self.excel_app:
                self.excel_app.ScreenUpdating = False
                self.excel_app.Calculation = -4135  # xlCalculationManual

            start_row = start_row or self.config.get_start_row()
            end_row = end_row or self.detect_end_row()

            if end_col is None:
                detected = self._detect_protected_column(start_col)
                end_col = (detected - 1) if detected else 51

            start_col_letter = self._number_to_column_letter(start_col)
            end_col_letter = self._number_to_column_letter(end_col)
            range_str = f"{start_col_letter}{start_row}:{end_col_letter}{end_row}"

            target_range = self.worksheet.Range(range_str)
            target_range.ClearContents()

            num_rows = end_row - start_row + 1
            num_cols = end_col - start_col + 1
            cleared_estimate = num_rows * num_cols

            logger.info(f"Đã xóa số lượng ({range_str}, ~{cleared_estimate} ô)")
            return cleared_estimate

        except Exception as e:
            logger.error(f"Lỗi khi xóa số lượng: {e}")
            raise RuntimeError(f"Không thể xóa số lượng: {str(e)}")
        finally:
            if self.excel_app:
                self.excel_app.Calculation = -4105  # xlCalculationAutomatic
                self.excel_app.ScreenUpdating = True

    def format_header_row_no_decimal(self, header_row: int = 18, start_col: int = 7) -> int:
        if self.worksheet is None:
            raise RuntimeError("Chưa chọn worksheet nào")

        try:
            if self.excel_app:
                self.excel_app.ScreenUpdating = False

            end_col = self._detect_protected_column(start_col)
            if end_col is None:
                end_col = 51

            start_col_letter = self._number_to_column_letter(start_col)
            end_col_letter = self._number_to_column_letter(end_col)
            range_str = f"{start_col_letter}{header_row}:{end_col_letter}{header_row}"

            self.worksheet.Range(range_str).NumberFormat = "0"

            formatted_cols = end_col - start_col + 1
            logger.info(f"Đã format {range_str} về số nguyên ({formatted_cols} cột)")
            return formatted_cols

        except Exception as e:
            logger.error(f"Lỗi khi format header row: {e}")
            raise RuntimeError(f"Không thể format header row: {str(e)}")
        finally:
            if self.excel_app:
                self.excel_app.ScreenUpdating = True

    def _column_letter_to_number(self, column: str) -> int:
        column = column.upper()
        result = 0
        for char in column:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result
    
    def _number_to_column_letter(self, col_num: int) -> str:
        result = ""
        while col_num > 0:
            col_num -= 1
            result = chr(col_num % 26 + ord('A')) + result
            col_num //= 26
        return result

    def _cleanup_on_error(self) -> None:
        try:
            if self.workbook:
                self.workbook.Close(SaveChanges=False)
        except Exception:
            pass
        
        try:
            if self.excel_app:
                self.excel_app.Quit()
        except Exception:
            pass
        
        self.workbook = None
        self.worksheet = None
        self.excel_app = None
    
    def detach(self, save_changes: bool = False) -> None:
        try:
            if self.workbook:
                if save_changes:
                    self.workbook.Save()
                    logger.info("Đã lưu workbook")

                self.workbook = None
                self.worksheet = None
                logger.info("Đã detach khỏi workbook (Excel vẫn mở)")

            if self.excel_app:
                self.excel_app = None
                logger.info("Đã detach khỏi Excel Application (Excel vẫn chạy)")

        except Exception as e:
            logger.error(f"Lỗi khi detach COM objects: {e}")
            self.workbook = None
            self.worksheet = None
            self.excel_app = None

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

