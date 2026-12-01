from dataclasses import dataclass, field
from typing import Dict, List, Tuple
import logging

from excel_automation.sheet_utils import normalize_size_value

logger = logging.getLogger(__name__)


def build_box_columns(
    start_col: int,
    end_col: int,
    box_start_values: tuple,
    box_end_values: tuple,
    carton_count_values: tuple
) -> Dict[int, Tuple[int, int]]:
    column_box_info: Dict[int, Tuple[int, int]] = {}
    max_box_end = 0
    partial_columns: List[int] = []

    num_cols = max(
        len(box_start_values),
        len(box_end_values),
        len(carton_count_values)
    )

    for col_offset in range(num_cols):
        column_number = start_col + col_offset
        if column_number > end_col:
            break

        box_start_value = box_start_values[col_offset] if col_offset < len(box_start_values) else None
        box_end_value = box_end_values[col_offset] if col_offset < len(box_end_values) else None

        if box_start_value is not None and box_end_value is not None:
            try:
                box_start = int(box_start_value)
                box_end = int(box_end_value)
                if box_start <= box_end and box_start > 0:
                    column_box_info[column_number] = (box_start, box_end)
                    if box_end > max_box_end:
                        max_box_end = box_end
                    continue
            except (ValueError, TypeError):
                pass

        carton_count_value = carton_count_values[col_offset] if col_offset < len(carton_count_values) else None
        if carton_count_value is not None:
            try:
                carton_count = float(carton_count_value)
                if 0 < carton_count < 1:
                    partial_columns.append(column_number)
            except (ValueError, TypeError):
                pass

    if partial_columns and max_box_end > 0:
        partial_box = max_box_end + 1
        for column_number in partial_columns:
            column_box_info[column_number] = (partial_box, partial_box)
        logger.info(f"Thùng lẻ: {len(partial_columns)} cột được gán thùng {partial_box}")

    if not column_box_info:
        logger.warning(
            f"Không dựng được dải thùng nào từ cột {start_col}-{end_col}: "
            f"{len(box_start_values)} ô từ-thùng, {len(box_end_values)} ô đến-thùng, "
            f"{len(carton_count_values)} ô số carton đã đọc"
        )

    return column_box_info


@dataclass
class SizeLayout:
    size: str
    row: int
    total_pcs: int = 0
    columns: List[int] = field(default_factory=list)


def _read_row(worksheet, row: int, start_col: int, end_col: int) -> Tuple[tuple, bool]:
    try:
        raw = worksheet.Range(
            worksheet.Cells(row, start_col),
            worksheet.Cells(row, end_col)
        ).Value
    except Exception as e:
        logger.warning(f"Không đọc được dòng {row}: {e}")
        return (), False

    if raw is None:
        return (), True
    if not isinstance(raw, tuple):
        return (raw,), True
    first = raw[0]
    return (first if isinstance(first, tuple) else raw), True


def scan_box_columns_with_status(
    worksheet,
    box_start_row: int = 15,
    box_end_row: int = 16,
    carton_count_row: int = 18,
    start_col: int = 7,
    end_col: int = 38
) -> Tuple[Dict[int, Tuple[int, int]], bool]:
    box_start_values, start_ok = _read_row(worksheet, box_start_row, start_col, end_col)
    box_end_values, end_ok = _read_row(worksheet, box_end_row, start_col, end_col)
    carton_count_values, count_ok = _read_row(worksheet, carton_count_row, start_col, end_col)

    scan_ok = start_ok and end_ok and count_ok

    box_columns = build_box_columns(
        start_col, end_col, box_start_values, box_end_values, carton_count_values
    )

    if not scan_ok:
        logger.warning(
            "scan_box_columns: đọc dòng thùng thất bại, không thể kết luận "
            "sheet đã có layout hay chưa"
        )

    logger.info(
        f"scan_box_columns: cột {start_col}-{end_col} -> "
        f"{len(box_columns)} cột thùng hợp lệ"
    )
    return box_columns, scan_ok


def scan_box_columns(
    worksheet,
    box_start_row: int = 15,
    box_end_row: int = 16,
    carton_count_row: int = 18,
    start_col: int = 7,
    end_col: int = 38
) -> Dict[int, Tuple[int, int]]:
    box_columns, _ = scan_box_columns_with_status(
        worksheet, box_start_row, box_end_row, carton_count_row, start_col, end_col
    )
    return box_columns


def scan_size_columns(
    worksheet,
    size_column: str,
    start_row: int,
    end_row: int,
    box_columns: Dict[int, Tuple[int, int]]
) -> Dict[str, SizeLayout]:
    layouts, _ = scan_size_columns_with_status(
        worksheet, size_column, start_row, end_row, box_columns
    )
    return layouts


def scan_size_columns_with_status(
    worksheet,
    size_column: str,
    start_row: int,
    end_row: int,
    box_columns: Dict[int, Tuple[int, int]]
) -> Tuple[Dict[str, SizeLayout], bool]:
    if not box_columns:
        logger.warning("scan_size_columns: không có cột thùng nào, bỏ qua")
        return {}, True

    try:
        raw_sizes = worksheet.Range(
            f"{size_column}{start_row}:{size_column}{end_row}"
        ).Value
    except Exception as e:
        logger.warning(f"Không đọc được cột size {size_column}: {e}")
        return {}, False

    if raw_sizes is None:
        return {}, True
    if not isinstance(raw_sizes, tuple):
        raw_sizes = ((raw_sizes,),)

    size_to_row: Dict[str, int] = {}
    for row_offset, row_tuple in enumerate(raw_sizes):
        cell_value = row_tuple[0] if isinstance(row_tuple, tuple) else row_tuple
        if cell_value is None or str(cell_value).strip() == "":
            continue
        size_str = normalize_size_value(cell_value)
        if size_str and size_str not in size_to_row:
            size_to_row[size_str] = start_row + row_offset

    if not size_to_row:
        logger.warning(f"scan_size_columns: không tìm thấy size nào ở cột {size_column}")
        return {}, True

    min_col = min(box_columns)
    max_col = max(box_columns)

    try:
        block = worksheet.Range(
            worksheet.Cells(start_row, min_col),
            worksheet.Cells(end_row, max_col)
        ).Value
    except Exception as e:
        logger.warning(f"Không đọc được khối số lượng: {e}")
        return {}, False

    if block is None:
        return {}, True
    if not isinstance(block, tuple):
        block = ((block,),)

    sorted_columns = sorted(box_columns)
    layouts: Dict[str, SizeLayout] = {}

    for size, row in size_to_row.items():
        row_offset = row - start_row
        if row_offset < 0 or row_offset >= len(block):
            continue

        row_data = block[row_offset]
        if not isinstance(row_data, tuple):
            row_data = (row_data,)

        layout = SizeLayout(size=size, row=row)

        for column_number in sorted_columns:
            col_offset = column_number - min_col
            if col_offset < 0 or col_offset >= len(row_data):
                continue

            cell_value = row_data[col_offset]
            if cell_value is None:
                continue

            try:
                quantity = int(float(cell_value))
            except (ValueError, TypeError):
                logger.warning(
                    f"Size {size} tại cột {column_number} có giá trị không hợp lệ: {cell_value}"
                )
                continue

            if quantity <= 0:
                continue

            layout.total_pcs += quantity
            layout.columns.append(column_number)

        if layout.columns:
            layouts[size] = layout

    multi_column = [s for s, l in layouts.items() if len(l.columns) > 1]
    logger.info(
        f"scan_size_columns: cột {size_column}[{start_row}:{end_row}] -> "
        f"{len(size_to_row)} size trong sheet, {len(layouts)} size có số lượng, "
        f"{len(multi_column)} size trải nhiều cột"
    )

    return layouts, True
