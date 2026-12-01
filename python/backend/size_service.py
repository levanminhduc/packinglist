import logging
from typing import Any, Callable, Dict, List, Optional

from excel_automation.box.box_column_scanner import (
    scan_box_columns_with_status,
    scan_size_columns_with_status,
)
from excel_automation.sheet_utils import convert_column_letter_to_index
from excel_automation.template_layout import DEFAULT_SCAN_END_COLUMN

logger = logging.getLogger(__name__)

XL_TO_LEFT = -4159
HEADER_PROBE_ROWS = (14, 15, 16, 17, 18)

BOX_SCAN_FAILED_STATUS = "Không đọc được dải thùng từ Excel - hãy bấm 🔄 Refresh Số Liệu"
SIZE_SCAN_FAILED_STATUS = "Không đọc được số liệu size từ Excel - hãy bấm 🔄 Refresh Số Liệu"
READ_FAILED_STATUS = "Lỗi khi đọc số liệu từ Excel"


def _detect_scan_end_column(worksheet: Any) -> int:
    last_column = 0
    for row in HEADER_PROBE_ROWS:
        try:
            column = int(
                worksheet.Cells(row, worksheet.Columns.Count).End(XL_TO_LEFT).Column
            )
        except Exception as error:
            logger.warning("Không dò được cột cuối ở dòng %s: %s", row, error)
            continue
        last_column = max(last_column, column)

    if last_column <= 1:
        logger.warning(
            "Không dò được cột cuối, dùng mặc định %s cột", DEFAULT_SCAN_END_COLUMN
        )
        return DEFAULT_SCAN_END_COLUMN
    return last_column


def _empty(scan_ok: bool, status: str) -> Dict[str, Any]:
    return {
        "scan_ok": scan_ok,
        "column_map": {},
        "quantities": {},
        "multi_column_sizes": [],
        "box_column_count": 0,
        "status": status,
    }


def load_size_layout(
    worksheet: Any,
    column: str,
    start_row: int,
    end_row: int,
    available_sizes: List[str],
    scan_box_columns: Optional[Callable[..., Any]] = None,
    scan_size_columns: Optional[Callable[..., Any]] = None,
) -> Dict[str, Any]:
    scan_box = scan_box_columns or (
        lambda ws, start_col, end_col: scan_box_columns_with_status(
            ws, start_col=start_col, end_col=end_col
        )
    )
    scan_sizes = scan_size_columns or scan_size_columns_with_status

    try:
        scan_end_column = _detect_scan_end_column(worksheet)
        box_start_col = convert_column_letter_to_index(column) + 1

        box_columns, box_scan_ok = scan_box(
            worksheet,
            box_start_col,
            max(scan_end_column, box_start_col),
        )

        if not box_scan_ok:
            logger.warning("Đọc dải thùng thất bại, không xác định được layout sheet")
            return _empty(False, BOX_SCAN_FAILED_STATUS)

        if not box_columns:
            logger.info("Không tìm thấy dải thùng nào, sheet chưa được xử lý")
            return _empty(True, f"Đã quét {len(available_sizes)} sizes - Chưa có dải thùng")

        layouts, size_scan_ok = scan_sizes(
            worksheet, column, start_row, end_row, box_columns
        )

        if not size_scan_ok:
            logger.warning("Đọc số liệu size thất bại, không xác định được layout sheet")
            return _empty(False, SIZE_SCAN_FAILED_STATUS)

        column_map: Dict[str, List[int]] = {}
        quantities: Dict[str, int] = {}
        multi_column_sizes: List[str] = []

        for size, layout in layouts.items():
            if size not in available_sizes:
                logger.warning("Size %s có dữ liệu nhưng không có trên UI", size)
                continue

            column_map[size] = list(layout.columns)
            quantities[size] = layout.total_pcs
            if len(layout.columns) > 1:
                multi_column_sizes.append(size)

        if not column_map:
            return _empty(True, f"Đã quét {len(available_sizes)} sizes - Chưa có số liệu")

        status = f"Đã load {len(column_map)} size từ Excel"
        if multi_column_sizes:
            status += (
                f" - {len(multi_column_sizes)} size trải nhiều cột "
                f"({', '.join(multi_column_sizes)}), sửa trực tiếp trong Excel"
            )

        logger.info(
            "Đã load %s size từ Excel, %s cột thùng, %s size trải nhiều cột",
            len(column_map), len(box_columns), len(multi_column_sizes),
        )

        return {
            "scan_ok": True,
            "column_map": column_map,
            "quantities": quantities,
            "multi_column_sizes": multi_column_sizes,
            "box_column_count": len(box_columns),
            "status": status,
        }

    except Exception as error:
        logger.error("Lỗi khi load số liệu từ Excel: %s", error)
        return _empty(False, READ_FAILED_STATUS)
