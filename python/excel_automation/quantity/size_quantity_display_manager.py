from typing import Dict, List, Optional, Set, Tuple
from win32com.client import CDispatch
import logging

from excel_automation.com.com_state import bulk_mode
from excel_automation.config.size_filter_config import SizeFilterConfig
from excel_automation.quantity.box_column_planner import plan_box_columns
from excel_automation.quantity.carton_allocation_calculator import AllocationResult
from excel_automation.sheet_utils import (
    column_values,
    convert_column_letter_to_index,
    find_last_data_row,
    normalize_size_value,
    row_values,
)
from excel_automation.template_layout import (
    BOX_END_ROW,
    BOX_START_ROW,
    DEFAULT_BOX_START_COLUMN,
)

logger = logging.getLogger(__name__)


class SizeQuantityDisplayManager:

    def __init__(self, config: SizeFilterConfig):
        self.config = config
        self.last_skipped_sizes: List[str] = []

    def _first_box_column(self, size_column: str) -> int:
        return convert_column_letter_to_index(size_column) + 1

    def _detect_end_row(self, worksheet: CDispatch, size_column: str) -> int:
        return find_last_data_row(
            worksheet,
            convert_column_letter_to_index(size_column),
            self.config.get_start_row(),
        )

    def _read_size_rows(
        self,
        worksheet: CDispatch,
        size_column: str,
        start_row: Optional[int],
        end_row: Optional[int],
    ) -> Dict[str, int]:
        start_row = start_row or self.config.get_start_row()
        end_row = end_row or self._detect_end_row(worksheet, size_column)

        raw_values = worksheet.Range(f"{size_column}{start_row}:{size_column}{end_row}").Value

        size_rows: Dict[str, int] = {}
        for row_offset, cell_value in enumerate(column_values(raw_values)):
            if cell_value is None:
                continue
            size = normalize_size_value(cell_value)
            if size and size not in size_rows:
                size_rows[size] = start_row + row_offset

        logger.debug("Đã map %s size với dòng tương ứng", len(size_rows))
        return size_rows

    def _resolve_column(
        self,
        size: str,
        positional_column: int,
        column_map: Optional[Dict[str, List[int]]],
    ) -> Optional[int]:
        if not column_map:
            return positional_column

        mapped_columns = column_map.get(size)
        if not mapped_columns:
            logger.warning(
                "Size %s không có trong layout đã đọc từ sheet, bỏ qua để không ghi đè cột của size khác",
                size,
            )
            return None

        if len(mapped_columns) > 1:
            logger.warning(
                "Size %s trải trên %s cột, bỏ qua để không ghi đè sai ô",
                size, len(mapped_columns),
            )
            return None

        return mapped_columns[0]

    def write_quantities_to_excel(
        self,
        excel_app: CDispatch,
        worksheet: CDispatch,
        selected_sizes: List[str],
        size_quantities: Dict[str, Optional[int]],
        size_column: str,
        start_row: Optional[int] = None,
        end_row: Optional[int] = None,
        column_map: Optional[Dict[str, List[int]]] = None,
    ) -> int:
        size_rows = self._read_size_rows(worksheet, size_column, start_row, end_row)
        first_box_column = self._first_box_column(size_column)

        written_count = 0
        skipped_sizes: List[str] = []
        self.last_skipped_sizes = skipped_sizes

        try:
            with bulk_mode(excel_app):
                for position, size in enumerate(selected_sizes):
                    if size not in size_quantities:
                        continue

                    quantity = size_quantities[size]
                    column_number = None
                    if size in size_rows:
                        column_number = self._resolve_column(
                            size, first_box_column + position, column_map
                        )
                    else:
                        logger.warning("Size %s không có dòng trên sheet", size)

                    if column_number is None:
                        if quantity is not None:
                            skipped_sizes.append(size)
                        continue

                    worksheet.Cells(size_rows[size], column_number).Value = quantity
                    logger.debug(
                        "Size %s: ghi %s vào ô (%s, %s)",
                        size, quantity, size_rows[size], column_number,
                    )
                    written_count += 1

            if skipped_sizes:
                logger.warning(
                    "Đã bỏ qua %s size không ghi được: %s",
                    len(skipped_sizes), ", ".join(skipped_sizes),
                )
            logger.info("Đã ghi %s ô số lượng", written_count)
            return written_count

        except Exception as e:
            logger.error(f"Lỗi khi ghi số lượng vào Excel: {e}", exc_info=True)
            raise

    def _formula_columns(
        self,
        worksheet: CDispatch,
        row: int,
        first_column: int,
        last_column: int,
    ) -> Set[int]:
        try:
            formulas = row_values(
                worksheet.Range(
                    worksheet.Cells(row, first_column),
                    worksheet.Cells(row, last_column),
                ).Formula
            )
            return {
                first_column + offset
                for offset, formula in enumerate(formulas)
                if isinstance(formula, str) and formula.startswith("=")
            }
        except Exception as e:
            logger.warning(f"Lỗi khi đọc công thức dòng {row}, kiểm tra từng ô: {e}")

        formula_columns: Set[int] = set()
        for column in range(first_column, last_column + 1):
            try:
                if worksheet.Cells(row, column).HasFormula:
                    formula_columns.add(column)
            except Exception:
                continue
        return formula_columns

    def write_allocated_quantities_to_excel(
        self,
        excel_app: CDispatch,
        worksheet: CDispatch,
        allocation_result: AllocationResult,
        selected_sizes: List[str],
        size_column: str,
        start_row: Optional[int] = None,
        end_row: Optional[int] = None,
    ) -> Tuple[int, int]:
        size_rows = self._read_size_rows(worksheet, size_column, start_row, end_row)
        first_box_column = self._first_box_column(size_column)
        column_shift = first_box_column - DEFAULT_BOX_START_COLUMN
        assignments = plan_box_columns(allocation_result, selected_sizes)

        written_count = 0
        numbered_columns: Set[int] = set()

        try:
            with bulk_mode(excel_app):
                start_formulas: Set[int] = set()
                end_formulas: Set[int] = set()
                if assignments:
                    last_column = max(a.column for a in assignments) + column_shift
                    start_formulas = self._formula_columns(
                        worksheet, BOX_START_ROW, first_box_column, last_column
                    )
                    end_formulas = self._formula_columns(
                        worksheet, BOX_END_ROW, first_box_column, last_column
                    )

                for assignment in assignments:
                    if assignment.size not in size_rows:
                        logger.warning("Size %s không có dòng trên sheet", assignment.size)
                        continue

                    column_number = assignment.column + column_shift
                    worksheet.Cells(size_rows[assignment.size], column_number).Value = assignment.quantity
                    written_count += 1

                    if column_number in numbered_columns:
                        continue
                    numbered_columns.add(column_number)

                    if column_number not in start_formulas:
                        worksheet.Cells(BOX_START_ROW, column_number).Value = assignment.box_start
                    if column_number not in end_formulas:
                        worksheet.Cells(BOX_END_ROW, column_number).Value = assignment.box_end
                    logger.debug(
                        "Cột %s: size %s, %s pcs, thùng %s-%s",
                        column_number, assignment.size, assignment.quantity,
                        assignment.box_start, assignment.box_end,
                    )

            logger.info(
                "Đã ghi %s ô, %s cột, tổng %s thùng",
                written_count, len(numbered_columns), allocation_result.total_boxes,
            )
            return written_count, len(numbered_columns)

        except Exception as e:
            logger.error(f"Lỗi khi ghi số lượng phân thùng vào Excel: {e}", exc_info=True)
            raise
