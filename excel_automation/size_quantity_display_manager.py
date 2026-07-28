from typing import Dict, List, Optional, Tuple
from win32com.client import CDispatch
import logging

from excel_automation.size_filter_config import SizeFilterConfig
from excel_automation.carton_allocation_calculator import AllocationResult
from excel_automation.utils import get_size_sort_key, normalize_size_value, find_last_data_row

logger = logging.getLogger(__name__)


class SizeQuantityDisplayManager:
    
    def __init__(self, config: SizeFilterConfig):
        self.config = config
        self.last_skipped_sizes: List[str] = []

    def _detect_end_row(self, worksheet: CDispatch, reference_column: str = 'A') -> int:
        """Tự nhận diện dòng cuối cùng có dữ liệu."""
        col_num = self._column_letter_to_number(reference_column)
        start_row = self.config.get_start_row()
        return find_last_data_row(worksheet, col_num, start_row)

    def _get_size_row_mapping(
        self,
        worksheet: CDispatch,
        column: str,
        start_row: int,
        end_row: int
    ) -> Dict[str, List[int]]:
        size_rows: Dict[str, List[int]] = {}

        raw_values = worksheet.Range(f"{column}{start_row}:{column}{end_row}").Value

        if raw_values is None:
            return size_rows

        if not isinstance(raw_values, tuple):
            raw_values = ((raw_values,),)

        for row_offset, row_tuple in enumerate(raw_values):
            cell_value = row_tuple[0] if isinstance(row_tuple, tuple) else row_tuple

            if cell_value is not None:
                size_str = normalize_size_value(cell_value)

                if size_str:
                    if size_str not in size_rows:
                        size_rows[size_str] = []
                    size_rows[size_str].append(start_row + row_offset)

        logger.info(f"Đã map {len(size_rows)} sizes với các dòng tương ứng")
        return size_rows
    
    def write_quantities_to_excel(
        self,
        excel_app: CDispatch,
        worksheet: CDispatch,
        selected_sizes: List[str],
        size_quantities: Dict[str, Optional[int]],
        current_quantities: Dict[str, Optional[int]],
        size_column: str,
        start_row: Optional[int] = None,
        end_row: Optional[int] = None,
        column_map: Optional[Dict[str, List[int]]] = None
    ) -> int:
        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self._detect_end_row(worksheet)

        size_row_mapping = self._get_size_row_mapping(
            worksheet,
            size_column,
            start_row,
            end_row
        )

        written_count = 0
        skipped_sizes: List[str] = []
        self.last_skipped_sizes = skipped_sizes

        try:
            excel_app.ScreenUpdating = False
            excel_app.Calculation = -4135  # xlCalculationManual

            for position, size in enumerate(selected_sizes, start=1):
                if size not in size_row_mapping:
                    logger.warning(f"Size {size} không tìm thấy trong mapping")
                    if size in size_quantities and size_quantities[size] is not None:
                        skipped_sizes.append(size)
                    continue

                if not column_map:
                    column_number = 6 + position
                else:
                    mapped_columns = column_map.get(size)

                    if not mapped_columns:
                        logger.warning(
                            f"Size {size} không có trong layout đã đọc từ sheet, "
                            f"bỏ qua để không ghi đè cột của size khác"
                        )
                        if size in size_quantities and size_quantities[size] is not None:
                            skipped_sizes.append(size)
                        continue

                    if len(mapped_columns) > 1:
                        logger.warning(
                            f"Size {size} trải trên {len(mapped_columns)} cột, "
                            f"bỏ qua để không ghi đè sai ô"
                        )
                        if size in size_quantities and size_quantities[size] is not None:
                            skipped_sizes.append(size)
                        continue

                    column_number = mapped_columns[0]

                row_number = size_row_mapping[size][0]

                if size in size_quantities:
                    quantity = size_quantities[size]

                    if quantity is not None:
                        worksheet.Cells(row_number, column_number).Value = quantity
                        logger.info(
                            f"Đã ghi size {size}: {quantity} thùng vào cell "
                            f"({row_number}, {column_number})"
                        )
                        written_count += 1
                    elif size in current_quantities and current_quantities[size] is not None:
                        worksheet.Cells(row_number, column_number).Value = None
                        logger.info(
                            f"Đã xóa size {size} tại cell ({row_number}, {column_number})"
                        )

            if skipped_sizes:
                logger.warning(
                    f"Đã bỏ qua {len(skipped_sizes)} size không ghi được: "
                    f"{', '.join(skipped_sizes)}"
                )

            logger.info(f"Đã ghi {written_count} cells thành công")
            return written_count

        except Exception as e:
            logger.error(f"Lỗi khi ghi số lượng vào Excel: {e}", exc_info=True)
            raise
        finally:
            excel_app.Calculation = -4105  # xlCalculationAutomatic
            excel_app.ScreenUpdating = True
    
    def get_current_quantities(
        self,
        worksheet: CDispatch,
        selected_sizes: List[str],
        size_column: str,
        start_row: Optional[int] = None,
        end_row: Optional[int] = None,
        column_map: Optional[Dict[str, List[int]]] = None
    ) -> Dict[str, Optional[int]]:
        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self._detect_end_row(worksheet)

        size_row_mapping = self._get_size_row_mapping(
            worksheet,
            size_column,
            start_row,
            end_row
        )

        current_quantities: Dict[str, Optional[int]] = {}

        if not selected_sizes:
            return current_quantities

        if column_map:
            return self._read_quantities_by_column_map(
                worksheet,
                selected_sizes,
                size_row_mapping,
                column_map,
                start_row,
                end_row
            )

        block_values = None
        max_column = 6 + len(selected_sizes)
        try:
            block_values = worksheet.Range(
                worksheet.Cells(start_row, 7),
                worksheet.Cells(end_row, max_column)
            ).Value
        except Exception as e:
            logger.warning(f"Lỗi khi đọc vùng số lượng ({start_row}:{end_row}): {e}")

        if block_values is not None and not isinstance(block_values, tuple):
            block_values = ((block_values,),)

        for position, size in enumerate(selected_sizes, start=1):
            column_number = 6 + position

            if size in size_row_mapping:
                row_number = size_row_mapping[size][0]

                cell_value = None
                if block_values is not None:
                    row_offset = row_number - start_row
                    col_offset = column_number - 7
                    if 0 <= row_offset < len(block_values):
                        row_data = block_values[row_offset]
                        if not isinstance(row_data, tuple):
                            row_data = (row_data,)
                        if 0 <= col_offset < len(row_data):
                            cell_value = row_data[col_offset]

                if cell_value is not None:
                    try:
                        quantity = int(cell_value)
                        current_quantities[size] = quantity
                        logger.info(
                            f"Đọc size {size}: {quantity} thùng từ cell "
                            f"({row_number}, {column_number})"
                        )
                    except (ValueError, TypeError):
                        current_quantities[size] = None
                        logger.warning(
                            f"Size {size} tại cell ({row_number}, {column_number}) "
                            f"có giá trị không hợp lệ: {cell_value}"
                        )
                else:
                    current_quantities[size] = None
            else:
                logger.warning(f"Size {size} không tìm thấy trong mapping")
                current_quantities[size] = None

        logger.info(f"Đã đọc số lượng hiện tại cho {len(current_quantities)} sizes")
        return current_quantities

    def _read_quantities_by_column_map(
        self,
        worksheet: CDispatch,
        selected_sizes: List[str],
        size_row_mapping: Dict[str, List[int]],
        column_map: Dict[str, List[int]],
        start_row: int,
        end_row: int
    ) -> Dict[str, Optional[int]]:
        current_quantities: Dict[str, Optional[int]] = {}

        all_columns = [col for cols in column_map.values() for col in cols]

        if not all_columns:
            for size in selected_sizes:
                current_quantities[size] = None
            return current_quantities

        min_column = min(all_columns)
        max_column = max(all_columns)

        block_values = None
        try:
            block_values = worksheet.Range(
                worksheet.Cells(start_row, min_column),
                worksheet.Cells(end_row, max_column)
            ).Value
        except Exception as e:
            logger.warning(f"Lỗi khi đọc vùng số lượng ({start_row}:{end_row}): {e}")

        if block_values is not None and not isinstance(block_values, tuple):
            block_values = ((block_values,),)

        for size in selected_sizes:
            mapped_columns = column_map.get(size)

            if not mapped_columns:
                logger.warning(
                    f"Size {size} không có trong layout đã đọc từ sheet"
                )
                current_quantities[size] = None
                continue

            if size not in size_row_mapping:
                logger.warning(f"Size {size} không tìm thấy trong mapping")
                current_quantities[size] = None
                continue

            row_number = size_row_mapping[size][0]
            row_offset = row_number - start_row

            row_data: Optional[tuple] = None
            if block_values is not None and 0 <= row_offset < len(block_values):
                candidate = block_values[row_offset]
                row_data = candidate if isinstance(candidate, tuple) else (candidate,)

            total: Optional[int] = None

            for column_number in mapped_columns:
                cell_value = None
                if row_data is not None:
                    col_offset = column_number - min_column
                    if 0 <= col_offset < len(row_data):
                        cell_value = row_data[col_offset]

                if cell_value is None:
                    continue

                try:
                    quantity = int(float(cell_value))
                except (ValueError, TypeError):
                    logger.warning(
                        f"Size {size} tại cell ({row_number}, {column_number}) "
                        f"có giá trị không hợp lệ: {cell_value}"
                    )
                    continue

                total = quantity if total is None else total + quantity

            current_quantities[size] = total

            if total is not None:
                logger.info(
                    f"Đọc size {size}: {total} từ {len(mapped_columns)} cột "
                    f"{mapped_columns} dòng {row_number}"
                )

        logger.info(
            f"Đã đọc số lượng hiện tại theo layout cho {len(current_quantities)} sizes"
        )
        return current_quantities

    def _column_letter_to_number(self, column: str) -> int:
        column = column.upper()
        result = 0
        for char in column:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result

    def _has_formula(self, worksheet: CDispatch, row: int, column: int) -> bool:
        try:
            cell = worksheet.Cells(row, column)
            if cell.HasFormula:
                return True
            return False
        except Exception:
            return False

    def _read_formula_columns(
        self,
        worksheet: CDispatch,
        row: int,
        start_col: int,
        end_col: int
    ) -> Dict[int, bool]:
        formula_cols: Dict[int, bool] = {}

        try:
            formulas_raw = worksheet.Range(
                worksheet.Cells(row, start_col),
                worksheet.Cells(row, end_col)
            ).Formula
        except Exception as e:
            logger.warning(f"Lỗi khi đọc công thức dòng {row}: {e}")
            return formula_cols

        if formulas_raw is None:
            return formula_cols

        if not isinstance(formulas_raw, tuple):
            formulas_raw = ((formulas_raw,),)

        formula_row = formulas_raw[0] if isinstance(formulas_raw[0], tuple) else formulas_raw

        for col_offset, formula in enumerate(formula_row):
            has_formula = isinstance(formula, str) and formula.startswith("=")
            formula_cols[start_col + col_offset] = has_formula

        return formula_cols

    def write_allocated_quantities_to_excel(
        self,
        excel_app: CDispatch,
        worksheet: CDispatch,
        allocation_result: AllocationResult,
        selected_sizes: List[str],
        size_column: str,
        start_row: Optional[int] = None,
        end_row: Optional[int] = None,
        box_start_row: int = 15,
        box_end_row: int = 16
    ) -> Tuple[int, int]:
        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self._detect_end_row(worksheet)

        size_row_mapping = self._get_size_row_mapping(
            worksheet,
            size_column,
            start_row,
            end_row
        )

        sorted_sizes = sorted(selected_sizes, key=get_size_sort_key)

        column_assignments: List[Dict] = []
        current_box = 1
        current_column = 7

        for size in sorted_sizes:
            if size not in allocation_result.allocations:
                continue

            alloc = allocation_result.allocations[size]
            if alloc.full_boxes > 0:
                box_start = current_box
                box_end = current_box + alloc.full_boxes - 1

                column_assignments.append({
                    'type': 'full',
                    'size': size,
                    'column': current_column,
                    'quantity': alloc.full_qty,
                    'box_start': box_start,
                    'box_end': box_end
                })

                current_box = box_end + 1
                current_column += 1

        for i, carton in enumerate(allocation_result.combined_cartons):
            box_start = current_box
            box_end = current_box

            for size in carton.sizes:
                if size in size_row_mapping:
                    column_assignments.append({
                        'type': 'combined',
                        'size': size,
                        'column': current_column,
                        'quantity': carton.quantities[size],
                        'box_start': box_start,
                        'box_end': box_end,
                        'carton_index': i
                    })

            current_box += 1
            current_column += 1

        written_count = 0
        columns_used = 0

        try:
            excel_app.ScreenUpdating = False
            excel_app.Calculation = -4135  # xlCalculationManual

            processed_columns = set()

            start_formula_cols: Dict[int, bool] = {}
            end_formula_cols: Dict[int, bool] = {}
            if column_assignments:
                max_assigned_col = max(a['column'] for a in column_assignments)
                start_formula_cols = self._read_formula_columns(
                    worksheet, box_start_row, 7, max_assigned_col
                )
                end_formula_cols = self._read_formula_columns(
                    worksheet, box_end_row, 7, max_assigned_col
                )

            for assignment in column_assignments:
                size = assignment['size']
                column_number = assignment['column']
                quantity = assignment['quantity']
                box_start = assignment['box_start']
                box_end = assignment['box_end']

                if size not in size_row_mapping:
                    logger.warning(f"Size {size} khong tim thay trong mapping")
                    continue

                row_number = size_row_mapping[size][0]

                worksheet.Cells(row_number, column_number).Value = quantity
                logger.info(
                    f"Da ghi size {size}: {quantity} pcs vao cell "
                    f"({row_number}, {column_number})"
                )
                written_count += 1

                if column_number not in processed_columns:
                    if column_number in start_formula_cols:
                        start_has_formula = start_formula_cols[column_number]
                    else:
                        start_has_formula = self._has_formula(worksheet, box_start_row, column_number)

                    if column_number in end_formula_cols:
                        end_has_formula = end_formula_cols[column_number]
                    else:
                        end_has_formula = self._has_formula(worksheet, box_end_row, column_number)

                    if not start_has_formula:
                        worksheet.Cells(box_start_row, column_number).Value = box_start
                    else:
                        logger.info(
                            f"Bo qua ghi dong {box_start_row} cot {column_number} "
                            f"vi co cong thuc"
                        )

                    if not end_has_formula:
                        worksheet.Cells(box_end_row, column_number).Value = box_end
                    else:
                        logger.info(
                            f"Bo qua ghi dong {box_end_row} cot {column_number} "
                            f"vi co cong thuc"
                        )

                    if not start_has_formula or not end_has_formula:
                        logger.info(
                            f"Da ghi From/To Ctn: {box_start}-{box_end} vao cot {column_number}"
                        )

                    processed_columns.add(column_number)
                    columns_used += 1

            logger.info(
                f"Da ghi {written_count} cells, {columns_used} cot, "
                f"tong {allocation_result.total_boxes} thung"
            )
            return written_count, columns_used

        except Exception as e:
            logger.error(f"Loi khi ghi so luong vao Excel: {e}", exc_info=True)
            raise
        finally:
            excel_app.Calculation = -4105  # xlCalculationAutomatic
            excel_app.ScreenUpdating = True
