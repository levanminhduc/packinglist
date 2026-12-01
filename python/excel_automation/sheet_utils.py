"""
Module chứa các hàm tiện ích chung.
"""

from typing import Any, List, Optional, Tuple
import logging

logger = logging.getLogger(__name__)

XL_TO_LEFT = -4159


def column_values(raw: Any) -> list:
    if raw is None:
        return []
    if not isinstance(raw, tuple):
        return [raw]
    return [row[0] if isinstance(row, tuple) else row for row in raw]


def row_values(raw: Any) -> tuple:
    if raw is None:
        return ()
    if not isinstance(raw, tuple):
        return (raw,)
    if raw and isinstance(raw[0], tuple):
        return raw[0]
    return raw


def block_values(raw: Any) -> tuple:
    if raw is None:
        return ()
    if not isinstance(raw, tuple):
        return ((raw,),)
    return tuple(row if isinstance(row, tuple) else (row,) for row in raw)


def find_last_header_column(worksheet: Any, rows: Any) -> int:
    last_column = 0
    for row in rows:
        try:
            column = int(
                worksheet.Cells(row, worksheet.Columns.Count).End(XL_TO_LEFT).Column
            )
        except Exception as error:
            logger.warning("Không dò được cột cuối ở dòng %s: %s", row, error)
            continue
        last_column = max(last_column, column)

    if last_column <= 1:
        raise RuntimeError("Không dò được cột cuối trên các dòng header")
    return last_column


def find_last_data_row(worksheet, col_num: int, start_row: int = 19, max_scan: int = 10000,
                       chunk_size: int = 500) -> int:
    """
    Tìm dòng cuối cùng có dữ liệu trong worksheet (COM automation).
    Quét từ start_row xuống cho đến khi gặp ô trống, đọc theo khối để giảm COM calls.

    Args:
        worksheet: COM worksheet object
        col_num: Số cột cần quét (1-based)
        start_row: Dòng bắt đầu quét
        max_scan: Giới hạn số dòng quét tối đa
        chunk_size: Số dòng đọc mỗi lần qua COM

    Returns:
        Số dòng cuối cùng có dữ liệu, hoặc start_row nếu không tìm thấy
    """
    limit = start_row + max_scan
    first_empty = limit + 1
    row = start_row

    while row <= limit:
        chunk_end = min(row + chunk_size - 1, limit)
        try:
            raw = worksheet.Range(
                worksheet.Cells(row, col_num),
                worksheet.Cells(chunk_end, col_num)
            ).Value
        except Exception:
            first_empty = row
            break

        if raw is None:
            first_empty = row
            break

        empty_offset = None
        for offset, cell_value in enumerate(column_values(raw)):
            if cell_value is None or str(cell_value).strip() == "":
                empty_offset = offset
                break

        if empty_offset is not None:
            first_empty = row + empty_offset
            break

        row = chunk_end + 1

    result = first_empty - 1
    if result < start_row:
        logger.warning(f"Không tìm thấy dữ liệu từ dòng {start_row}, cột {col_num}")
        return start_row

    logger.debug(f"Nhận diện dòng cuối: {result} (cột {col_num}, bắt đầu từ {start_row})")
    return result


def normalize_size_value(cell_value) -> str:
    """
    Chuẩn hóa giá trị size từ Excel cell thành string nhất quán.
    Số lẻ (0.5, 1.5, 7,5...) được LÀM TRÒN LÊN thành số nguyên.

    Xử lý tất cả các trường hợp COM automation trả về:
      - None → ""
      - float 38.0 → "038"
      - float 0.5 → "001" (làm tròn lên)
      - float 1.5 → "002" (làm tròn lên)
      - int 38 → "038"
      - str "38" → "038"
      - str "38.0" → "038"
      - str "0,5" → "001" (dấu phẩy VN, làm tròn lên)
      - str "7,5" → "008" (dấu phẩy VN, làm tròn lên)
      - str "XL", "S", "M" → "XL", "S", "M" (giữ nguyên)

    Args:
        cell_value: Giá trị đọc từ Excel cell (có thể là None, int, float, str)

    Returns:
        Size string đã chuẩn hóa, hoặc "" nếu không hợp lệ
    """
    import math

    if cell_value is None:
        return ""

    # COM automation thường trả về float cho số nguyên (38 → 38.0)
    if isinstance(cell_value, float):
        # Luôn làm tròn lên: 38.0 → 38, 0.5 → 1, 1.5 → 2
        return str(math.ceil(cell_value)).zfill(3)

    if isinstance(cell_value, int):
        return str(cell_value).strip().zfill(3)

    # Xử lý string
    size_str = str(cell_value).strip()
    if not size_str:
        return ""

    # Chuẩn hóa dấu phẩy VN → dấu chấm (0,5 → 0.5, 38,5 → 38.5)
    normalized = size_str
    if ',' in normalized and '.' not in normalized:
        candidate = normalized.replace(',', '.')
        try:
            float(candidate)
            normalized = candidate
        except (ValueError, TypeError):
            pass

    # Thử parse như số → làm tròn lên
    try:
        num = float(normalized)
        return str(math.ceil(num)).zfill(3)
    except (ValueError, TypeError):
        # Không phải số → giữ nguyên ("XL", "S", "M",...)
        return size_str


def get_size_sort_key(size: str) -> tuple:
    """
    Tạo sort key cho size để sắp xếp theo thứ tự: XS, S, M, L, XL, XXL, XXXL.

    Args:
        size: Size cần sắp xếp

    Returns:
        Tuple (priority, numeric_value) để sắp xếp
    """
    size_upper = size.upper().strip()

    size_order = {
        'XS': 0,
        'S': 1,
        'M': 2,
        'L': 3,
        'XL': 4,
        'XXL': 5,
        'XXXL': 6
    }

    if size_upper in size_order:
        return (0, size_order[size_upper])

    if size.replace('.', '').replace('-', '').replace(',', '').isdigit():
        try:
            # Chuẩn hóa dấu phẩy VN → dấu chấm trước khi parse
            normalized = size.replace(',', '.') if ',' in size and '.' not in size else size
            return (1, float(normalized))
        except ValueError:
            return (2, size)

    return (2, size)


def find_size_insert_row(row_sizes: List[Tuple[int, str]], new_size: str) -> Optional[int]:
    """
    Tìm dòng cần chèn size mới để giữ thứ tự tăng dần.

    Args:
        row_sizes: Danh sách (số dòng, size đã chuẩn hóa) theo thứ tự dòng tăng dần
        new_size: Size mới đã chuẩn hóa

    Returns:
        Số dòng cần chèn vào (dòng hiện tại sẽ bị đẩy xuống),
        hoặc None nếu size mới lớn hơn tất cả size hiện có
    """
    new_key = get_size_sort_key(new_size)

    for row, size in row_sizes:
        if get_size_sort_key(size) > new_key:
            return row

    return None


def convert_column_letter_to_index(column_letter: str) -> int:
    """
    Chuyển đổi chữ cái cột thành index số.
    
    Args:
        column_letter: Chữ cái cột (vd: 'A', 'AB')
        
    Returns:
        Index số (1-based)
    """
    result = 0
    for char in column_letter.upper():
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result


def convert_index_to_column_letter(index: int) -> str:
    result = ""
    while index > 0:
        index -= 1
        result = chr(index % 26 + ord('A')) + result
        index //= 26
    return result
