from dataclasses import dataclass, field
from typing import List, Dict, Tuple, Optional, Any
from win32com.client import CDispatch
import win32clipboard
import logging
import math

from excel_automation.box.box_column_scanner import build_box_columns
from excel_automation.com.com_state import bulk_mode
from excel_automation.box.box_list_export_config import BoxListExportConfig
from excel_automation.config.size_filter_config import SizeFilterConfig
from excel_automation.sheet_utils import (
    get_size_sort_key,
    normalize_size_value,
    find_last_data_row,
)

logger = logging.getLogger(__name__)

XL_TO_LEFT = -4159


@dataclass
class BoxRange:
    sizes: List[str]
    box_start: int
    box_end: int
    column_number: int
    total_pcs: Optional[int] = None
    items_per_box: Optional[int] = None
    size_quantities: Dict[str, int] = field(default_factory=dict)

    def is_valid(self) -> bool:
        return self.box_start <= self.box_end and self.box_start > 0

    def is_combined(self) -> bool:
        return len(self.sizes) > 1

    def is_partial(self) -> bool:
        if self.is_combined():
            return False
        if self.total_pcs is None or self.items_per_box is None:
            return False
        return self.total_pcs < self.items_per_box

    def get_size_label(self, separator: str = "/") -> str:
        if self.is_combined():
            parts = []
            for size in self.sizes:
                formatted = self._format_size(size)
                quantity = self.size_quantities.get(size)
                if quantity is None:
                    parts.append(formatted)
                else:
                    parts.append(f"{formatted}:{quantity}PCS")
            return separator.join(parts)

        label = separator.join(self._format_size(s) for s in self.sizes)

        if self.is_partial() and self.total_pcs is not None:
            label = f"{label}/{self.total_pcs}PCS"

        return label

    def _format_size(self, size: str) -> str:
        try:
            if '.' in size:
                num = float(size)
                if num == int(num):
                    return str(int(num))
                return size

            num = int(size)
            return str(num)
        except (ValueError, TypeError):
            return size

    def get_box_numbers(self) -> List[int]:
        return list(range(self.box_start, self.box_end + 1))


@dataclass
class BoxListExportResult:
    success: bool
    text: str = ""
    error_message: str = ""
    box_ranges: List[BoxRange] = field(default_factory=list)
    total_boxes: int = 0
    header: str = ""
    total_columns: int = 1

    def get_summary(self) -> str:
        if not self.success:
            return f"Lỗi: {self.error_message}"

        combined_count = sum(1 for br in self.box_ranges if br.is_combined())
        single_count = len(self.box_ranges) - combined_count

        summary_parts = []
        if single_count > 0:
            summary_parts.append(f"{single_count} size đơn")
        if combined_count > 0:
            summary_parts.append(f"{combined_count} size kết hợp")

        summary = " và ".join(summary_parts) if summary_parts else "0 size"
        column_info = f", {self.total_columns} cột" if self.total_columns > 1 else ""
        return f"Đã xuất {summary}, tổng {self.total_boxes} thùng{column_info}"


class BoxListExportManager:
    
    MAX_SIZE_ROW_SCAN = 2000
    BASE_FONT_SIZE = 11.0
    COLUMN_WIDTH_PADDING = 2.5
    BOLD_WIDTH_FACTOR = 1.08

    def __init__(
        self,
        config: BoxListExportConfig,
        size_filter_config: Optional[SizeFilterConfig] = None
    ):
        self.config = config
        self.size_filter_config = size_filter_config or SizeFilterConfig()
        self.last_diagnostics: Dict[str, Any] = {}
        self._logged_column_probe = False

    def _detect_last_column(self, worksheet: CDispatch, rows: List[int]) -> int:
        last_column = 0
        for row in rows:
            try:
                column = int(
                    worksheet.Cells(row, worksheet.Columns.Count).End(XL_TO_LEFT).Column
                )
            except Exception as e:
                logger.warning(f"Không dò được cột cuối ở dòng {row}: {e}")
                continue
            last_column = max(last_column, column)

        if last_column <= 1:
            raise RuntimeError("Không dò được cột cuối trên các dòng header")
        return last_column

    def _log_column_probe(self, worksheet: CDispatch, detected_column: int) -> None:
        if self._logged_column_probe:
            return
        self._logged_column_probe = True
        try:
            used_range = worksheet.UsedRange
            used_last_column = used_range.Column + used_range.Columns.Count - 1
        except Exception as e:
            logger.info(f"Không so sánh được với UsedRange: {e}")
            return
        logger.info(
            f"Cột cuối theo UsedRange: {used_last_column}, "
            f"theo dò header: {detected_column}"
        )

    def _resolve_size_location(self, worksheet: CDispatch) -> Tuple[str, int, int]:
        size_column = self.size_filter_config.get_column()
        size_data_start_row = self.size_filter_config.get_start_row()

        configured_end_row = max(
            self.size_filter_config.get_end_row(),
            self.config.get_size_data_end_row()
        )

        try:
            detected_end_row = find_last_data_row(
                worksheet, 1, size_data_start_row, max_scan=self.MAX_SIZE_ROW_SCAN
            )
        except Exception as e:
            logger.warning(f"Không dò được dòng cuối cột A, dùng cấu hình: {e}")
            detected_end_row = size_data_start_row

        size_data_end_row = max(configured_end_row, detected_end_row)

        box_column = self.config.get_size_column()
        if box_column != size_column:
            logger.warning(
                f"Cột size trong box_list_export_config ({box_column}) khác "
                f"size_filter_config ({size_column}); dùng {size_column}"
            )

        return size_column, size_data_start_row, size_data_end_row

    def read_box_ranges(
        self,
        worksheet: CDispatch,
        selected_sizes: List[str]
    ) -> Dict[str, List[Tuple[int, int, int, int]]]:
        box_start_row = self.config.get_box_start_row()
        box_end_row = self.config.get_box_end_row()
        carton_count_row = self.config.get_carton_count_row()

        size_column, size_data_start_row, size_data_end_row = self._resolve_size_location(
            worksheet
        )
        size_column_number = self._column_letter_to_number(size_column)

        read_errors: List[str] = []

        try:
            max_column = self._detect_last_column(
                worksheet, [box_start_row, box_end_row, carton_count_row]
            )
            scan_end_column = max(39, max_column + 1)
            self._log_column_probe(worksheet, max_column)
        except Exception as e:
            read_errors.append(f"Cột cuối: {e}")
            logger.warning(f"Không dò được cột cuối, dùng mặc định 39 cột: {e}")
            scan_end_column = 39

        try:
            range_str = f"{size_column}{size_data_start_row}:{size_column}{size_data_end_row}"
            raw_size_values = worksheet.Range(range_str).Value
        except Exception as e:
            read_errors.append(f"Cột size {size_column}: {e}")
            logger.warning(f"Không đọc được cột size {size_column}: {e}")
            raw_size_values = None

        size_to_row: Dict[str, int] = {}
        if raw_size_values is not None:
            if not isinstance(raw_size_values, tuple):
                raw_size_values = ((raw_size_values,),)
            for row_offset, row_tuple in enumerate(raw_size_values):
                cell_value = row_tuple[0] if isinstance(row_tuple, tuple) else row_tuple
                if cell_value is not None and str(cell_value).strip() != "":
                    size_str = normalize_size_value(cell_value)
                    if size_str:
                        size_to_row[size_str] = size_data_start_row + row_offset

        start_col = size_column_number + 1
        end_col = max(scan_end_column - 1, start_col)

        try:
            box_start_values_raw = worksheet.Range(
                worksheet.Cells(box_start_row, start_col),
                worksheet.Cells(box_start_row, end_col)
            ).Value
        except Exception as e:
            read_errors.append(f"Dòng từ-thùng {box_start_row}: {e}")
            logger.warning(f"Không đọc được dòng từ-thùng {box_start_row}: {e}")
            box_start_values_raw = None

        try:
            box_end_values_raw = worksheet.Range(
                worksheet.Cells(box_end_row, start_col),
                worksheet.Cells(box_end_row, end_col)
            ).Value
        except Exception as e:
            read_errors.append(f"Dòng đến-thùng {box_end_row}: {e}")
            logger.warning(f"Không đọc được dòng đến-thùng {box_end_row}: {e}")
            box_end_values_raw = None

        try:
            carton_count_values_raw = worksheet.Range(
                worksheet.Cells(carton_count_row, start_col),
                worksheet.Cells(carton_count_row, end_col)
            ).Value
        except Exception as e:
            read_errors.append(f"Dòng số carton {carton_count_row}: {e}")
            logger.warning(f"Không đọc được dòng số carton {carton_count_row}: {e}")
            carton_count_values_raw = None

        if box_start_values_raw is not None and not isinstance(box_start_values_raw, tuple):
            box_start_values_raw = ((box_start_values_raw,),)
        if box_end_values_raw is not None and not isinstance(box_end_values_raw, tuple):
            box_end_values_raw = ((box_end_values_raw,),)
        if carton_count_values_raw is not None and not isinstance(carton_count_values_raw, tuple):
            carton_count_values_raw = ((carton_count_values_raw,),)

        box_start_values = box_start_values_raw[0] if box_start_values_raw else ()
        box_end_values = box_end_values_raw[0] if box_end_values_raw else ()
        carton_count_values = carton_count_values_raw[0] if carton_count_values_raw else ()

        column_box_info = build_box_columns(
            start_col, end_col, box_start_values, box_end_values, carton_count_values
        )

        box_ranges: Dict[str, List[Tuple[int, int, int, int]]] = {}
        sizes_matched = 0
        sizes_with_quantity = 0

        for size in selected_sizes:
            if size not in size_to_row:
                logger.warning(
                    f"Size {size} không tìm thấy trong cột {size_column}"
                    f"[{size_data_start_row}:{size_data_end_row}]"
                )
                box_ranges[size] = []
                continue

            sizes_matched += 1
            size_row = size_to_row[size]

            try:
                size_row_values_raw = worksheet.Range(
                    worksheet.Cells(size_row, start_col),
                    worksheet.Cells(size_row, end_col)
                ).Value
            except Exception as e:
                read_errors.append(f"Dòng size {size} ({size_row}): {e}")
                logger.warning(f"Không đọc được dòng {size_row} của size {size}: {e}")
                box_ranges[size] = []
                continue

            if size_row_values_raw is not None and not isinstance(size_row_values_raw, tuple):
                size_row_values_raw = ((size_row_values_raw,),)

            size_row_values = size_row_values_raw[0] if size_row_values_raw else ()

            size_box_ranges: List[Tuple[int, int, int, int]] = []
            has_quantity = False

            for col_offset in range(len(size_row_values)):
                column_number = start_col + col_offset
                quantity_value = size_row_values[col_offset]

                if quantity_value is None:
                    continue

                try:
                    quantity = int(float(quantity_value))
                    if quantity <= 0:
                        continue
                except (ValueError, TypeError):
                    continue

                has_quantity = True

                if column_number not in column_box_info:
                    continue

                box_start, box_end = column_box_info[column_number]
                size_box_ranges.append((box_start, box_end, column_number, quantity))

            if has_quantity:
                sizes_with_quantity += 1

            box_ranges[size] = size_box_ranges

        self.last_diagnostics = {
            'size_column': size_column,
            'size_start_row': size_data_start_row,
            'size_end_row': size_data_end_row,
            'sizes_in_column': len(size_to_row),
            'sizes_selected': len(selected_sizes),
            'sizes_matched': sizes_matched,
            'sizes_with_quantity': sizes_with_quantity,
            'box_start_row': box_start_row,
            'box_end_row': box_end_row,
            'carton_count_row': carton_count_row,
            'scan_col_start': start_col,
            'scan_col_end': end_col,
            'box_columns': len(column_box_info),
            'read_errors': read_errors,
        }

        logger.info(
            f"read_box_ranges: cột size {size_column}"
            f"[{size_data_start_row}:{size_data_end_row}] -> {len(size_to_row)} size trong sheet, "
            f"{sizes_matched}/{len(selected_sizes)} size đã chọn khớp, "
            f"{sizes_with_quantity} size có số lượng; "
            f"dải thùng dòng {box_start_row}/{box_end_row} cột "
            f"{self._column_number_to_letter(start_col)}-{self._column_number_to_letter(end_col)} "
            f"-> {len(column_box_info)} cột thùng hợp lệ"
        )
        if read_errors:
            logger.warning(f"read_box_ranges gặp {len(read_errors)} lỗi đọc: {read_errors}")

        return box_ranges

    def detect_combined_sizes(
        self,
        selected_sizes: List[str],
        box_ranges: Dict[str, List[Tuple[int, int, int, int]]],
        items_per_box: Optional[int] = None
    ) -> List[BoxRange]:
        if not self.config.is_combined_detection_enabled():
            result = []
            for size in selected_sizes:
                size_ranges = box_ranges.get(size, [])
                for box_start, box_end, column_number, quantity in size_ranges:
                    result.append(BoxRange(
                        [size], box_start, box_end, column_number,
                        total_pcs=quantity, items_per_box=items_per_box,
                        size_quantities={size: quantity}
                    ))
            return result

        groups: Dict[Tuple[int, int], List[Tuple[str, int, int]]] = {}

        for size in selected_sizes:
            size_ranges = box_ranges.get(size, [])
            for box_start, box_end, column_number, quantity in size_ranges:
                key = (box_start, box_end)
                if key not in groups:
                    groups[key] = []
                groups[key].append((size, column_number, quantity))

        result = []
        for (box_start, box_end), size_list in groups.items():
            size_quantities: Dict[str, int] = {}
            for size, _, qty in size_list:
                size_quantities[size] = size_quantities.get(size, 0) + qty

            sizes = list(size_quantities.keys())
            column_number = size_list[0][1]
            total_pcs = sum(size_quantities.values())

            if self.config.is_sort_combined_sizes_enabled():
                sizes.sort(key=get_size_sort_key)

            result.append(BoxRange(
                sizes, box_start, box_end, column_number,
                total_pcs=total_pcs, items_per_box=items_per_box,
                size_quantities=size_quantities
            ))

        result = sorted(result, key=lambda br: (br.is_partial(), br.box_start))

        return result

    def get_filename(self, workbook: CDispatch) -> str:
        try:
            full_name = workbook.Name
            if '.' in full_name:
                return full_name.rsplit('.', 1)[0]
            return full_name
        except Exception as e:
            logger.warning(f"Không thể lấy tên file: {e}")
            return "Unknown"

    def get_po_number(self, worksheet: CDispatch) -> str:
        try:
            po_row = self.config.get_po_cell_row()
            po_col = self.config.get_po_cell_column()
            col_num = self._column_letter_to_number(po_col)

            cell_value = worksheet.Cells(po_row, col_num).Value
            if cell_value is not None:
                value_str = str(cell_value)
                if value_str.endswith('.0'):
                    return value_str[:-2]
                return value_str
            return ""
        except Exception as e:
            logger.warning(f"Không thể đọc PO number: {e}")
            return ""

    def get_color_code(self, worksheet: CDispatch) -> str:
        try:
            color_row = self.config.get_color_cell_row()
            color_col = self.config.get_color_cell_column()
            col_num = self._column_letter_to_number(color_col)

            cell_value = worksheet.Cells(color_row, col_num).Value
            if cell_value is None:
                return ""

            value_str = str(cell_value).strip()
            if value_str.startswith("'"):
                value_str = value_str[1:]
            if value_str.endswith('.0'):
                value_str = value_str[:-2]
            return value_str
        except Exception as e:
            logger.warning(f"Không thể đọc mã màu: {e}")
            return ""

    def generate_header(
        self,
        workbook: CDispatch,
        worksheet: CDispatch,
        items_per_box: Optional[int] = None
    ) -> str:
        filename = self.get_filename(workbook)
        po_number = self.get_po_number(worksheet)
        color_code = self.get_color_code(worksheet)
        header = f"{filename}_PO:{po_number}"
        if color_code:
            header = f"{header}_COLOR:{color_code}"
        if items_per_box is not None:
            header = f"{header} / {items_per_box} PCS"
        return header

    def generate_sheet_name(self, workbook: CDispatch, worksheet: CDispatch) -> str:
        filename = self.get_filename(workbook)
        po_number = self.get_po_number(worksheet)

        if len(po_number) >= 4:
            po_suffix = po_number[-4:]
        else:
            po_suffix = po_number

        return f"{filename}_{po_suffix}"

    def create_new_sheet(self, workbook: CDispatch, worksheet: CDispatch) -> CDispatch:
        try:
            sheet_name = self.generate_sheet_name(workbook, worksheet)

            existing_names = [sheet.Name for sheet in workbook.Worksheets]
            if sheet_name in existing_names:
                counter = 1
                while f"{sheet_name}_{counter}" in existing_names:
                    counter += 1
                sheet_name = f"{sheet_name}_{counter}"

            new_sheet = workbook.Worksheets.Add()
            new_sheet.Name = sheet_name

            logger.info(f"Đã tạo sheet mới: {sheet_name}")
            return new_sheet
        except Exception as e:
            logger.error(f"Lỗi khi tạo sheet mới: {e}", exc_info=True)
            raise

    def split_into_columns(self, lines: List[str]) -> List[List[str]]:
        max_rows = self.config.get_max_rows_per_column()
        header_rows = self.config.get_header_rows()
        max_content_rows = max_rows - header_rows

        columns = []
        current_column = []

        for line in lines:
            if len(current_column) >= max_content_rows:
                columns.append(current_column)
                current_column = []
            current_column.append(line)

        if current_column:
            columns.append(current_column)

        return columns

    def generate_box_list_text(self, box_ranges: List[BoxRange]) -> str:
        separator = self.config.get_combined_size_separator()
        lines = []

        for box_range in box_ranges:
            size_label = box_range.get_size_label(separator)
            lines.append(f"SIZE {size_label}")

            for box_number in box_range.get_box_numbers():
                lines.append(str(box_number))

        return "\n".join(lines)
    
    def copy_to_clipboard(self, text: str) -> bool:
        try:
            win32clipboard.OpenClipboard()
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
            win32clipboard.CloseClipboard()
            logger.info("Đã copy text vào clipboard")
            return True
        except Exception as e:
            logger.error(f"Lỗi khi copy vào clipboard: {e}", exc_info=True)
            return False

    def compute_column_width(self, lines: List[str], font_size: int) -> float:
        widest = 0.0
        for line in lines:
            factor = self.BOLD_WIDTH_FACTOR if line.startswith("SIZE ") else 1.0
            widest = max(widest, len(line) * factor)

        scale = font_size / self.BASE_FONT_SIZE
        width = widest * scale + self.COLUMN_WIDTH_PADDING
        return round(max(width, self.config.get_min_column_width()), 2)

    def paste_and_format_to_excel(
        self,
        workbook: CDispatch,
        worksheet: CDispatch,
        box_ranges: List[BoxRange],
        new_sheet: CDispatch,
        start_column: str = "A",
        start_row: int = 1,
        items_per_box: Optional[int] = None
    ) -> bool:
        try:
            header = self.generate_header(workbook, worksheet, items_per_box)
            header_rows = self.config.get_header_rows()

            content_lines = []
            for box_range in box_ranges:
                separator = self.config.get_combined_size_separator()
                size_label = box_range.get_size_label(separator)
                content_lines.append(f"SIZE {size_label}")

                for box_number in box_range.get_box_numbers():
                    content_lines.append(str(box_number))

            columns = self.split_into_columns(content_lines)
            start_col_num = self._column_letter_to_number(start_column)
            font_size = self.config.get_data_font_size()

            new_sheet.Cells(start_row, start_col_num).Value = header
            new_sheet.Cells(start_row, start_col_num).Font.Bold = True
            new_sheet.Cells(start_row, start_col_num).Font.Size = 20
            new_sheet.Cells(start_row, start_col_num).HorizontalAlignment = -4131

            for col_idx, column_lines in enumerate(columns):
                col_num = start_col_num + col_idx
                data_start_row = start_row + header_rows

                if column_lines:
                    data_array = [[line] for line in column_lines]
                    data_end_row = data_start_row + len(column_lines) - 1
                    new_sheet.Range(
                        new_sheet.Cells(data_start_row, col_num),
                        new_sheet.Cells(data_end_row, col_num)
                    ).Value = data_array

                    data_range = new_sheet.Range(
                        new_sheet.Cells(data_start_row, col_num),
                        new_sheet.Cells(data_end_row, col_num)
                    )
                    data_range.HorizontalAlignment = -4108
                    data_range.Font.Size = font_size

                    new_sheet.Columns(col_num).ColumnWidth = self.compute_column_width(
                        column_lines, font_size
                    )

                    bold_rows = []
                    non_bold_rows = []
                    for line_idx, line in enumerate(column_lines):
                        row_num = data_start_row + line_idx
                        if line.startswith("SIZE "):
                            bold_rows.append(row_num)
                        else:
                            non_bold_rows.append(row_num)

                    if bold_rows:
                        bold_range = self._build_union_range(
                            new_sheet, bold_rows, col_num
                        )
                        if bold_range:
                            bold_range.Font.Bold = True

                    if non_bold_rows:
                        non_bold_range = self._build_union_range(
                            new_sheet, non_bold_rows, col_num
                        )
                        if non_bold_range:
                            non_bold_range.Font.Bold = False

            logger.info(f"Đã paste và format {len(columns)} cột vào sheet mới: {new_sheet.Name}")
            return True
        except Exception as e:
            logger.error(f"Lỗi khi paste vào Excel: {e}", exc_info=True)
            return False
    
    def step_read_box_ranges(
        self,
        worksheet: CDispatch,
        selected_sizes: List[str]
    ) -> Dict[str, List[Tuple[int, int, int, int]]]:
        return self.read_box_ranges(worksheet, selected_sizes)

    def _build_empty_result_message(self) -> str:
        diagnostics = self.last_diagnostics
        if not diagnostics:
            return "Không có size nào có dữ liệu box hợp lệ"

        base = "Không có size nào có dữ liệu box hợp lệ."
        parts: List[str] = []

        if diagnostics.get('sizes_matched', 0) == 0:
            parts.append(
                f"Không tìm thấy size nào đã chọn trong cột "
                f"{diagnostics.get('size_column')} dòng "
                f"{diagnostics.get('size_start_row')}-{diagnostics.get('size_end_row')} "
                f"(sheet có {diagnostics.get('sizes_in_column', 0)} size ở dải này)."
            )
            parts.append("Kiểm tra lại cột size trong cấu hình và sheet đang chọn.")
        elif diagnostics.get('box_columns', 0) == 0:
            parts.append(
                f"Không đọc được dải thùng ở dòng {diagnostics.get('box_start_row')} "
                f"(từ thùng) và {diagnostics.get('box_end_row')} (đến thùng), "
                f"cột {self._column_number_to_letter(diagnostics.get('scan_col_start', 7))}-"
                f"{self._column_number_to_letter(diagnostics.get('scan_col_end', 38))}."
            )
            parts.append("Kiểm tra hai dòng số thùng trong file có đúng vị trí không.")
        elif diagnostics.get('sizes_with_quantity', 0) == 0:
            parts.append("Các size đã chọn chưa có ô số lượng nào lớn hơn 0.")
        else:
            parts.append(
                f"Có {diagnostics.get('sizes_with_quantity')} size với số lượng nhưng "
                f"các cột đó nằm ngoài {diagnostics.get('box_columns')} cột thùng đã dựng được."
            )

        read_errors = diagnostics.get('read_errors') or []
        if read_errors:
            parts.append(f"Lỗi đọc Excel: {'; '.join(read_errors[:3])}")

        logger.error(f"Xuất danh sách thùng thất bại. Chẩn đoán: {diagnostics}")
        return base + "\n\n" + "\n".join(parts)

    def step_analyze_and_build_result(
        self,
        workbook: CDispatch,
        worksheet: CDispatch,
        selected_sizes: List[str],
        box_ranges_dict: Dict[str, List[Tuple[int, int, int, int]]],
        items_per_box: Optional[int] = None
    ) -> BoxListExportResult:
        valid_count = sum(
            1 for size_ranges in box_ranges_dict.values()
            if len(size_ranges) > 0
        )

        if valid_count == 0:
            return BoxListExportResult(
                success=False,
                error_message=self._build_empty_result_message()
            )

        box_ranges = self.detect_combined_sizes(
            selected_sizes, box_ranges_dict, items_per_box
        )

        partial_count = sum(1 for br in box_ranges if br.is_partial())
        logger.info(
            f"Đã phát hiện {len(box_ranges)} box ranges "
            f"({sum(1 for br in box_ranges if br.is_combined())} kết hợp, "
            f"{partial_count} thùng lẻ)"
        )

        header = self.generate_header(workbook, worksheet, items_per_box)

        content_lines = []
        for box_range in box_ranges:
            separator = self.config.get_combined_size_separator()
            size_label = box_range.get_size_label(separator)
            content_lines.append(f"SIZE {size_label}")
            for box_number in box_range.get_box_numbers():
                content_lines.append(str(box_number))

        columns = self.split_into_columns(content_lines)
        total_columns = len(columns)

        text_parts = []
        for col_idx, column_lines in enumerate(columns):
            text_parts.append(header)
            text_parts.append("")
            text_parts.extend(column_lines)
            if col_idx < len(columns) - 1:
                text_parts.append("")

        text = "\n".join(text_parts)
        total_boxes = sum(len(br.get_box_numbers()) for br in box_ranges)

        return BoxListExportResult(
            success=True,
            text=text,
            box_ranges=box_ranges,
            total_boxes=total_boxes,
            header=header,
            total_columns=total_columns
        )

    def export_box_list(
        self,
        excel_app: CDispatch,
        workbook: CDispatch,
        worksheet: CDispatch,
        selected_sizes: List[str],
        items_per_box: Optional[int] = None
    ) -> BoxListExportResult:
        logger.info(f"Bắt đầu xuất danh sách thùng cho {len(selected_sizes)} sizes")

        try:
            with bulk_mode(excel_app, manual_calculation=False):
                box_ranges_dict = self.step_read_box_ranges(worksheet, selected_sizes)

                result = self.step_analyze_and_build_result(
                    workbook, worksheet, selected_sizes,
                    box_ranges_dict, items_per_box
                )

                if result.success:
                    self.copy_to_clipboard(result.text)
                    logger.info(
                        f"Hoàn thành xuất danh sách thùng: "
                        f"{result.total_boxes} thùng, {result.total_columns} cột"
                    )

                return result

        except Exception as e:
            error_msg = f"Lỗi khi xuất danh sách thùng: {str(e)}"
            logger.error(error_msg, exc_info=True)
            return BoxListExportResult(success=False, error_message=error_msg)
    
    def _build_union_range(
        self,
        sheet: CDispatch,
        rows: List[int],
        col_num: int
    ) -> Optional[CDispatch]:
        if not rows:
            return None

        try:
            excel_app = sheet.Application
            result_range = sheet.Cells(rows[0], col_num)

            batch_size = 30
            for i in range(1, len(rows), batch_size):
                batch = rows[i:i + batch_size]
                for row in batch:
                    result_range = excel_app.Union(
                        result_range, sheet.Cells(row, col_num)
                    )

            return result_range
        except Exception as e:
            logger.warning(f"Không thể tạo union range, fallback từng cell: {e}")
            return None

    def validate_box_numbers(
        self,
        sheet: CDispatch,
        start_row: int = 3
    ) -> Tuple[bool, int, List[int]]:
        try:
            used_range = sheet.UsedRange
            last_row = used_range.Row + used_range.Rows.Count - 1
            last_col = used_range.Column + used_range.Columns.Count - 1

            if last_row < start_row:
                return True, 0, []

            start_col_letter = "A"
            end_col_letter = self._number_to_column_letter(last_col)
            range_str = f"{start_col_letter}{start_row}:{end_col_letter}{last_row}"
            raw_values = sheet.Range(range_str).Value

            if raw_values is None:
                return True, 0, []

            if not isinstance(raw_values, tuple):
                raw_values = ((raw_values,),)

            box_numbers = set()
            for row_tuple in raw_values:
                if not isinstance(row_tuple, tuple):
                    row_tuple = (row_tuple,)
                for cell_value in row_tuple:
                    if cell_value is not None:
                        try:
                            num = int(float(cell_value))
                            if num > 0:
                                box_numbers.add(num)
                        except (ValueError, TypeError):
                            pass

            if not box_numbers:
                return True, 0, []

            max_box = max(box_numbers)
            expected = set(range(1, max_box + 1))
            missing = sorted(expected - box_numbers)

            is_complete = len(missing) == 0

            if is_complete:
                logger.info(f"Kiểm tra thùng: Đủ {max_box} thùng (1-{max_box})")
            else:
                logger.warning(f"Kiểm tra thùng: Thiếu {len(missing)} số: {missing}")

            return is_complete, max_box, missing

        except Exception as e:
            logger.error(f"Lỗi khi kiểm tra số thùng: {e}")
            return False, 0, []

    def _number_to_column_letter(self, col_num: int) -> str:
        result = ""
        while col_num > 0:
            col_num -= 1
            result = chr(col_num % 26 + ord('A')) + result
            col_num //= 26
        return result

    def _column_letter_to_number(self, column: str) -> int:
        column = column.upper()
        result = 0
        for char in column:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result

    def _column_number_to_letter(self, column_number: int) -> str:
        letters = ""
        while column_number > 0:
            column_number, remainder = divmod(column_number - 1, 26)
            letters = chr(ord('A') + remainder) + letters
        return letters

