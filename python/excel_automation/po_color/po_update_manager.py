import re
from typing import Tuple, Optional
import logging

from excel_automation.sheet_utils import find_last_data_row, convert_column_letter_to_index

logger = logging.getLogger(__name__)


class POUpdateManager:

    def __init__(self, config):
        self.config = config

    def _find_last_data_row(self, worksheet) -> int:
        col_num = convert_column_letter_to_index(self.config.get_column())
        return find_last_data_row(worksheet, col_num, self.config.get_start_row())

    def get_data_range(self, worksheet) -> Tuple[int, int]:
        start_row = self.config.get_start_row()
        end_row = self._find_last_data_row(worksheet)
        return (start_row, end_row)

    def get_current_po(self, worksheet, column: str = 'A') -> str:
        start_row = self.config.get_start_row()
        col_num = convert_column_letter_to_index(column)

        try:
            cell_value = worksheet.Cells(start_row, col_num).Value
            if cell_value is not None:
                value_str = str(cell_value)
                if value_str.endswith('.0'):
                    return value_str[:-2]
                return value_str
            return ""
        except Exception as e:
            logger.error(f"Lỗi khi đọc PO: {e}")
            return ""

    def update_po_bulk(self, worksheet, new_po: str, column: str = 'A') -> int:
        start_row, end_row = self.get_data_range(worksheet)

        try:
            worksheet.Range(f"{column}{start_row}:{column}{end_row}").Value = new_po
            updated_count = end_row - start_row + 1

            logger.info(f"Đã cập nhật {updated_count} dòng PO thành '{new_po}'")
            return updated_count

        except Exception as e:
            logger.error(f"Lỗi khi cập nhật PO: {e}")
            raise RuntimeError(f"Không thể cập nhật PO: {str(e)}")

