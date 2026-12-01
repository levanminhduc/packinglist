from typing import Tuple
import logging

from excel_automation.sheet_utils import find_last_data_row, convert_column_letter_to_index

logger = logging.getLogger(__name__)


class ColorCodeUpdateManager:

    def __init__(self, config):
        self.config = config

    def _find_last_data_row(self, worksheet) -> int:
        col_num = convert_column_letter_to_index(self.config.get_column())
        return find_last_data_row(worksheet, col_num, self.config.get_start_row())

    def get_data_range(self, worksheet) -> Tuple[int, int]:
        start_row = self.config.get_start_row()
        end_row = self._find_last_data_row(worksheet)
        return (start_row, end_row)

    def get_current_color_code(self, worksheet, column: str = 'E') -> str:
        start_row = self.config.get_start_row()
        col_num = convert_column_letter_to_index(column)

        try:
            cell_value = worksheet.Cells(start_row, col_num).Value
            if cell_value is not None:
                value_str = str(cell_value)
                if value_str.startswith("'"):
                    return value_str[1:]
                return value_str
            return ""
        except Exception as e:
            logger.error(f"Lỗi khi đọc mã màu: {e}")
            return ""

    def update_color_code_bulk(self, worksheet, new_color_code: str, column: str = 'E') -> int:
        start_row, end_row = self.get_data_range(worksheet)

        try:
            prefixed_value = f"'{new_color_code}"

            worksheet.Range(f"{column}{start_row}:{column}{end_row}").Value = prefixed_value
            updated_count = end_row - start_row + 1

            logger.info(f"Đã cập nhật {updated_count} dòng mã màu thành '{prefixed_value}'")
            return updated_count

        except Exception as e:
            logger.error(f"Lỗi khi cập nhật mã màu: {e}")
            raise RuntimeError(f"Không thể cập nhật mã màu: {str(e)}")

