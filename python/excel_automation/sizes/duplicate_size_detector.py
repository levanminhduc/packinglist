from typing import Dict, List, Optional
import logging

from excel_automation.com.com_state import bulk_mode
from excel_automation.sheet_utils import column_values, normalize_size_value

logger = logging.getLogger(__name__)

MAX_RANGE_ADDRESS_LENGTH = 255


class DuplicateSizeDetector:

    def __init__(self, com_manager):
        self.com_manager = com_manager

    def detect_duplicates(
        self,
        column: Optional[str] = None,
        start_row: Optional[int] = None,
        end_row: Optional[int] = None
    ) -> Dict[str, List[int]]:
        worksheet = self.com_manager.worksheet
        if worksheet is None:
            return {}

        column = column or self.com_manager.config.get_column()
        start_row = start_row or self.com_manager.config.get_start_row()
        end_row = end_row or self.com_manager.detect_end_row()

        try:
            range_str = f"{column}{start_row}:{column}{end_row}"
            raw_values = worksheet.Range(range_str).Value

            if raw_values is None:
                return {}

            size_rows: Dict[str, List[int]] = {}

            for row_offset, cell_value in enumerate(column_values(raw_values)):
                if cell_value is not None:
                    size_str = normalize_size_value(cell_value)
                    if size_str:
                        actual_row = start_row + row_offset
                        if size_str not in size_rows:
                            size_rows[size_str] = []
                        size_rows[size_str].append(actual_row)

            duplicates = {
                size: rows
                for size, rows in size_rows.items()
                if len(rows) >= 2
            }

            if duplicates:
                logger.info(
                    f"Phát hiện {len(duplicates)} size trùng: "
                    f"{', '.join(f'{s}({len(r)} dòng)' for s, r in duplicates.items())}"
                )
            else:
                logger.info("Không phát hiện size trùng")

            return duplicates

        except Exception as e:
            logger.error(f"Lỗi khi detect size trùng: {e}")
            raise RuntimeError(f"Không thể quét size trùng: {str(e)}")

    @staticmethod
    def _build_row_addresses(sorted_rows: List[int]) -> List[str]:
        addresses: List[str] = []
        current: List[str] = []
        current_length = 0

        for row in sorted_rows:
            part = f"{row}:{row}"
            added_length = len(part) + (1 if current else 0)
            if current and current_length + added_length > MAX_RANGE_ADDRESS_LENGTH:
                addresses.append(",".join(current))
                current = []
                current_length = 0
                added_length = len(part)
            current.append(part)
            current_length += added_length

        if current:
            addresses.append(",".join(current))
        return addresses

    def delete_rows(self, rows_to_delete: List[int]) -> int:
        if not rows_to_delete:
            return 0

        worksheet = self.com_manager.worksheet
        excel_app = self.com_manager.excel_app

        sorted_rows = sorted(rows_to_delete, reverse=True)
        total_rows = len(sorted_rows)

        try:
            with bulk_mode(excel_app):
                for range_address in self._build_row_addresses(sorted_rows):
                    worksheet.Range(range_address).Delete()
                logger.info(f"Đã xóa {total_rows} dòng trùng (batch delete)")

                return total_rows

        except Exception as e:
            logger.error(f"Lỗi khi xóa dòng: {e}")
            raise RuntimeError(f"Lỗi khi xóa dòng trùng: {str(e)}")
