from typing import Dict, List, Tuple
import logging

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
