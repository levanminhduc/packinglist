# Xuất Danh Sách Thùng Khi Mở Lại Sheet — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Khi mở lại một sheet đã xử lý xong, UI tick đúng toàn bộ size có dữ liệu để bước "Xuất danh sách thùng" ra đủ số thùng (108/108 thay vì 82/108 trên sheet `9013501`).

**Architecture:** Thêm module thuần `excel_automation/box_column_scanner.py` xác định "size nằm ở cột nào" bằng cách đọc dải thùng thật ở row 15/16/18, thay cho quy ước suy đoán `6 + position`. `BoxListExportManager` và luồng load lại của UI cùng dùng module này nên không bao giờ lệch nhau. Đường ghi (`write_quantities_to_excel`) nhận thêm `column_map` để sửa đúng ô đang có dữ liệu.

**Tech Stack:** Python 3.13, `pywin32` (COM), `unittest` chạy qua `pytest`, tkinter (chỉ ở `ui/`).

## Global Constraints

- Spec gốc: `docs/superpowers/specs/2026-07-28-reopen-box-list-export-design.md`
- Python: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe` (dự án KHÔNG có venv; `python` trên PATH thiếu dependency)
- Chạy test: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/ -v`
- `excel_automation/` KHÔNG được import tkinter hay bất cứ thứ gì từ `ui/`
- KHÔNG viết comment trong code
- KHÔNG tạo file markdown tài liệu mới (ngoài spec/plan đã có)
- Type hints ở mọi hàm public
- Mỗi module dùng `logger = logging.getLogger(__name__)`
- Mọi text hiển thị cho người dùng và message lỗi viết bằng tiếng Việt
- Hằng số layout: dòng dữ liệu bắt đầu row 19, cột size mặc định `F`, row 15 = From Ctn, row 16 = To Ctn, row 18 = số carton, dữ liệu size bắt đầu từ cột 7 (`G`)
- Format output của danh sách thùng phải giữ nguyên 100%
- Nhánh làm việc: `feature/reopen-box-list-export`

---

## File Structure

| File | Trạng thái | Trách nhiệm |
|---|---|---|
| `excel_automation/box_column_scanner.py` | Tạo mới | Nguồn sự thật duy nhất cho "cột nào là cột thùng" và "size nằm ở cột nào". Thuần, không COM-dependent ở phần `build_box_columns` |
| `excel_automation/box_list_export_manager.py` | Sửa | Bỏ `_calculate_column_box_info`, gọi `build_box_columns` |
| `excel_automation/size_quantity_display_manager.py` | Sửa | `write_quantities_to_excel` nhận `column_map` |
| `ui/excel_realtime_controller.py` | Sửa | `_load_quantities_from_excel` dùng scanner; state `size_column_map`; truyền `column_map` vào 3 chỗ ghi |
| `tests/fakes.py` | Tạo mới | `FakeWorksheet`, `FakeCell`, `FakeRange`, `FakeSizeFilterConfig` dùng chung (chuyển từ `test_box_list_export_diagnostics.py`) |
| `tests/test_box_column_scanner.py` | Tạo mới | Unit test cho scanner |
| `tests/test_reopen_export_completeness.py` | Tạo mới | Test hồi quy end-to-end dựng lại layout sheet `9013501` |
| `tests/test_size_quantity_display_manager.py` | Tạo mới | Test `column_map` cho đường ghi |
| `tests/test_box_list_export_diagnostics.py` | Sửa | Import fake từ `tests/fakes.py` |

---

## Task 1: Tách fake dùng chung ra `tests/fakes.py`

**Files:**
- Create: `tests/fakes.py`
- Modify: `tests/test_box_list_export_diagnostics.py:1-91`

**Interfaces:**
- Consumes: không có
- Produces: `tests.fakes.FakeWorksheet(cells: Dict[Tuple[int, int], Any], used_last_column: int = 38)`, `tests.fakes.FakeCell`, `tests.fakes.FakeRange`, `tests.fakes.FakeSizeFilterConfig(column: str = "F", start_row: int = 19, end_row: int = 59)`, `tests.fakes.col_letter_to_number(letter: str) -> int`, `tests.fakes.fill_column_a(cells, start_row: int, end_row: int)`

- [ ] **Step 1: Tạo `tests/fakes.py`**

Chuyển nguyên văn các lớp đang nằm ở `tests/test_box_list_export_diagnostics.py` dòng 10-90 sang file mới:

```python
import re
from types import SimpleNamespace
from typing import Any, Dict, Optional, Tuple


def col_letter_to_number(letter: str) -> int:
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result


class FakeCell:
    def __init__(self, row: int, column: int):
        self.Row = row
        self.Column = column


class FakeRange:
    def __init__(self, value: Any):
        self.Value = value


class FakeWorksheet:
    RANGE_PATTERN = re.compile(r'^([A-Z]+)(\d+):([A-Z]+)(\d+)$')

    def __init__(self, cells: Dict[Tuple[int, int], Any], used_last_column: int = 38):
        self.cells = cells
        self.Name = "GOC"
        self.UsedRange = SimpleNamespace(
            Column=1,
            Columns=SimpleNamespace(Count=used_last_column)
        )

    def Cells(self, row: int, column: int) -> FakeCell:
        return FakeCell(row, column)

    def Range(self, first: Any, second: Optional[Any] = None) -> FakeRange:
        if second is None:
            match = self.RANGE_PATTERN.match(str(first).upper())
            if not match:
                raise ValueError(f"Range khong hop le: {first}")
            start_col = col_letter_to_number(match.group(1))
            start_row = int(match.group(2))
            end_col = col_letter_to_number(match.group(3))
            end_row = int(match.group(4))
        else:
            start_row, start_col = first.Row, first.Column
            end_row, end_col = second.Row, second.Column

        if start_row == end_row and start_col == end_col:
            return FakeRange(self.cells.get((start_row, start_col)))

        values = tuple(
            tuple(self.cells.get((row, col)) for col in range(start_col, end_col + 1))
            for row in range(start_row, end_row + 1)
        )
        return FakeRange(values)


class FakeSizeFilterConfig:
    def __init__(self, column: str = "F", start_row: int = 19, end_row: int = 59):
        self._column = column
        self._start_row = start_row
        self._end_row = end_row

    def get_column(self) -> str:
        return self._column

    def get_start_row(self) -> int:
        return self._start_row

    def get_end_row(self) -> int:
        return self._end_row


def fill_column_a(cells: Dict[Tuple[int, int], Any], start_row: int, end_row: int) -> None:
    for row in range(start_row, end_row + 1):
        cells[(row, 1)] = f"r{row}"
```

- [ ] **Step 2: Sửa `tests/test_box_list_export_diagnostics.py` để import từ `tests/fakes.py`**

Xoá dòng 10-90 (từ `def col_letter_to_number` đến hết `def fill_column_a`), giữ lại `make_manager`. Đầu file trở thành:

```python
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from tests.fakes import (
    FakeSizeFilterConfig,
    FakeWorksheet,
    col_letter_to_number,
    fill_column_a,
)


def make_manager(size_filter_config):
    from excel_automation.box_list_export_config import BoxListExportConfig
    from excel_automation.box_list_export_manager import BoxListExportManager

    return BoxListExportManager(BoxListExportConfig(), size_filter_config)
```

Nếu `tests/__init__.py` chưa tồn tại thì tạo file rỗng để `from tests.fakes import ...` hoạt động.

- [ ] **Step 3: Chạy test cũ để xác nhận không hỏng**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_box_list_export_diagnostics.py -v`
Expected: PASS toàn bộ (số test giữ nguyên như trước khi sửa)

- [ ] **Step 4: Commit**

```bash
git add tests/fakes.py tests/__init__.py tests/test_box_list_export_diagnostics.py
git commit -m "refactor(tests): tach FakeWorksheet ra tests/fakes.py de dung chung"
```

---

## Task 2: `build_box_columns` — dựng map cột → dải thùng

**Files:**
- Create: `excel_automation/box_column_scanner.py`
- Test: `tests/test_box_column_scanner.py`

**Interfaces:**
- Consumes: `tests.fakes.FakeWorksheet` (chỉ trong test)
- Produces: `excel_automation.box_column_scanner.build_box_columns(start_col: int, end_col: int, box_start_values: tuple, box_end_values: tuple, carton_count_values: tuple) -> Dict[int, Tuple[int, int]]` — trả `{số cột: (thùng đầu, thùng cuối)}`

Đây là phần logic đang nằm trong `BoxListExportManager._calculate_column_box_info` (`box_list_export_manager.py:321-379`), tách ra thành hàm thuần để cả UI lẫn bước Xuất cùng dùng. Luật:
- Cột hợp lệ khi row 15 và row 16 đều ép được về `int` và `0 < from <= to`
- Cột không hợp lệ nhưng row 18 có giá trị `0 < carton_count < 1` là **thùng lẻ** → gán số thùng `max(to) + 1`

- [ ] **Step 1: Viết test thất bại**

Tạo `tests/test_box_column_scanner.py`:

```python
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.box_column_scanner import build_box_columns


class TestBuildBoxColumns(unittest.TestCase):

    def test_nhan_cot_hop_le_va_loai_cot_dao_nguoc(self):
        result = build_box_columns(
            start_col=7,
            end_col=10,
            box_start_values=(1, 3, 109, 5),
            box_end_values=(2, 4, 108, 9),
            carton_count_values=(2, 2, 0, 5),
        )

        self.assertEqual(result, {7: (1, 2), 8: (3, 4), 10: (5, 9)})

    def test_loai_cot_co_nhan_chu(self):
        result = build_box_columns(
            start_col=7,
            end_col=9,
            box_start_values=(1, "Tot QTY", None),
            box_end_values=(2, None, " (KG)"),
            carton_count_values=(2, 108, None),
        )

        self.assertEqual(result, {7: (1, 2)})

    def test_cot_thung_le_duoc_gan_thung_cuoi_cong_mot(self):
        result = build_box_columns(
            start_col=7,
            end_col=9,
            box_start_values=(1, 3, None),
            box_end_values=(2, 4, None),
            carton_count_values=(2, 2, 0.4),
        )

        self.assertEqual(result[9], (5, 5))

    def test_khong_co_du_lieu_tra_ve_rong(self):
        result = build_box_columns(
            start_col=7,
            end_col=9,
            box_start_values=(None, None, None),
            box_end_values=(None, None, None),
            carton_count_values=(None, None, None),
        )

        self.assertEqual(result, {})


if __name__ == '__main__':
    unittest.main()
```

- [ ] **Step 2: Chạy test để xác nhận thất bại**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_box_column_scanner.py -v`
Expected: FAIL với `ModuleNotFoundError: No module named 'excel_automation.box_column_scanner'`

- [ ] **Step 3: Viết implementation tối thiểu**

Tạo `excel_automation/box_column_scanner.py`:

```python
from dataclasses import dataclass, field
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
```

Lưu ý khác biệt duy nhất so với `_calculate_column_box_info` gốc: thêm `if column_number > end_col: break` để hàm tôn trọng `end_col` khi tuple truyền vào dài hơn.

- [ ] **Step 4: Chạy test để xác nhận pass**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_box_column_scanner.py -v`
Expected: PASS 4/4

- [ ] **Step 5: Commit**

```bash
git add excel_automation/box_column_scanner.py tests/test_box_column_scanner.py
git commit -m "feat: them build_box_columns dung map cot -> dai thung"
```

---

## Task 3: `scan_box_columns` và `scan_size_columns` — đọc từ worksheet

**Files:**
- Modify: `excel_automation/box_column_scanner.py`
- Test: `tests/test_box_column_scanner.py`

**Interfaces:**
- Consumes: `build_box_columns` từ Task 2
- Produces:
  - `SizeLayout` dataclass với các thuộc tính `size: str`, `row: int`, `total_pcs: int`, `columns: List[int]`
  - `scan_box_columns(worksheet, box_start_row: int = 15, box_end_row: int = 16, carton_count_row: int = 18, start_col: int = 7, end_col: int = 38) -> Dict[int, Tuple[int, int]]`
  - `scan_size_columns(worksheet, size_column: str, start_row: int, end_row: int, box_columns: Dict[int, Tuple[int, int]]) -> Dict[str, SizeLayout]`

`scan_size_columns` cộng dồn PCS của một size qua **tất cả** cột thùng hợp lệ (size có thể vừa có cột thùng nguyên vừa nằm trong cột thùng ghép). Chỉ trả về size có ít nhất một ô > 0.

- [ ] **Step 1: Viết test thất bại**

Thêm vào `tests/test_box_column_scanner.py` (thêm import ở đầu file: `from tests.fakes import FakeWorksheet` và `from excel_automation.box_column_scanner import SizeLayout, scan_box_columns, scan_size_columns`):

```python
class TestScanBoxColumns(unittest.TestCase):

    def test_doc_dai_thung_tu_worksheet(self):
        cells = {
            (15, 7): 1, (16, 7): 2, (18, 7): 2,
            (15, 8): 3, (16, 8): 4, (18, 8): 2,
            (15, 9): "Tot QTY", (16, 9): None, (18, 9): 108,
        }
        worksheet = FakeWorksheet(cells)

        result = scan_box_columns(worksheet, 15, 16, 18, 7, 9)

        self.assertEqual(result, {7: (1, 2), 8: (3, 4)})


class TestScanSizeColumns(unittest.TestCase):

    def _worksheet_hai_size(self):
        cells = {
            (15, 7): 1, (16, 7): 2,
            (15, 8): 3, (16, 8): 4,
            (19, 6): "044", (19, 7): 20,
            (20, 6): "046", (20, 8): 20,
            (21, 6): "048",
        }
        return FakeWorksheet(cells)

    def test_chi_tra_ve_size_co_so_luong(self):
        result = scan_size_columns(
            self._worksheet_hai_size(), "F", 19, 21, {7: (1, 2), 8: (3, 4)}
        )

        self.assertEqual(sorted(result.keys()), ["044", "046"])
        self.assertEqual(result["044"].total_pcs, 20)
        self.assertEqual(result["044"].columns, [7])
        self.assertEqual(result["044"].row, 19)

    def test_size_tren_nhieu_cot_duoc_cong_don(self):
        cells = {
            (15, 7): 1, (16, 7): 5,
            (15, 8): 6, (16, 8): 6,
            (19, 6): "092", (19, 7): 50, (19, 8): 4,
        }
        worksheet = FakeWorksheet(cells)

        result = scan_size_columns(worksheet, "F", 19, 19, {7: (1, 5), 8: (6, 6)})

        self.assertEqual(result["092"].total_pcs, 54)
        self.assertEqual(result["092"].columns, [7, 8])

    def test_bo_qua_cot_khong_phai_cot_thung(self):
        cells = {
            (19, 6): "254", (19, 7): 10, (19, 37): 11.8,
        }
        worksheet = FakeWorksheet(cells)

        result = scan_size_columns(worksheet, "F", 19, 19, {7: (1, 1)})

        self.assertEqual(result["254"].total_pcs, 10)
        self.assertEqual(result["254"].columns, [7])

    def test_bo_qua_gia_tri_khong_parse_duoc(self):
        cells = {
            (19, 6): "044", (19, 7): "abc",
            (20, 6): "046", (20, 7): 10,
        }
        worksheet = FakeWorksheet(cells)

        result = scan_size_columns(worksheet, "F", 19, 20, {7: (1, 1)})

        self.assertEqual(list(result.keys()), ["046"])

    def test_khong_co_cot_thung_tra_ve_rong(self):
        result = scan_size_columns(self._worksheet_hai_size(), "F", 19, 21, {})

        self.assertEqual(result, {})
```

- [ ] **Step 2: Chạy test để xác nhận thất bại**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_box_column_scanner.py -v`
Expected: FAIL với `ImportError: cannot import name 'scan_box_columns'`

- [ ] **Step 3: Viết implementation**

Thêm vào cuối `excel_automation/box_column_scanner.py`:

```python
from excel_automation.utils import normalize_size_value


@dataclass
class SizeLayout:
    size: str
    row: int
    total_pcs: int = 0
    columns: List[int] = field(default_factory=list)


def _read_row(worksheet, row: int, start_col: int, end_col: int) -> tuple:
    try:
        raw = worksheet.Range(
            worksheet.Cells(row, start_col),
            worksheet.Cells(row, end_col)
        ).Value
    except Exception as e:
        logger.warning(f"Không đọc được dòng {row}: {e}")
        return ()

    if raw is None:
        return ()
    if not isinstance(raw, tuple):
        return (raw,)
    first = raw[0]
    return first if isinstance(first, tuple) else raw


def scan_box_columns(
    worksheet,
    box_start_row: int = 15,
    box_end_row: int = 16,
    carton_count_row: int = 18,
    start_col: int = 7,
    end_col: int = 38
) -> Dict[int, Tuple[int, int]]:
    box_start_values = _read_row(worksheet, box_start_row, start_col, end_col)
    box_end_values = _read_row(worksheet, box_end_row, start_col, end_col)
    carton_count_values = _read_row(worksheet, carton_count_row, start_col, end_col)

    box_columns = build_box_columns(
        start_col, end_col, box_start_values, box_end_values, carton_count_values
    )

    logger.info(
        f"scan_box_columns: cột {start_col}-{end_col} -> "
        f"{len(box_columns)} cột thùng hợp lệ"
    )
    return box_columns


def scan_size_columns(
    worksheet,
    size_column: str,
    start_row: int,
    end_row: int,
    box_columns: Dict[int, Tuple[int, int]]
) -> Dict[str, SizeLayout]:
    if not box_columns:
        logger.warning("scan_size_columns: không có cột thùng nào, bỏ qua")
        return {}

    try:
        raw_sizes = worksheet.Range(
            f"{size_column}{start_row}:{size_column}{end_row}"
        ).Value
    except Exception as e:
        logger.warning(f"Không đọc được cột size {size_column}: {e}")
        return {}

    if raw_sizes is None:
        return {}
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
        return {}

    min_col = min(box_columns)
    max_col = max(box_columns)

    try:
        block = worksheet.Range(
            worksheet.Cells(start_row, min_col),
            worksheet.Cells(end_row, max_col)
        ).Value
    except Exception as e:
        logger.warning(f"Không đọc được khối số lượng: {e}")
        return {}

    if block is None:
        return {}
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

    return layouts
```

Chuyển dòng `from excel_automation.utils import normalize_size_value` lên khối import ở đầu file.

- [ ] **Step 4: Chạy test để xác nhận pass**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_box_column_scanner.py -v`
Expected: PASS 10/10

- [ ] **Step 5: Commit**

```bash
git add excel_automation/box_column_scanner.py tests/test_box_column_scanner.py
git commit -m "feat: them scan_box_columns va scan_size_columns doc layout that tu sheet"
```

---

## Task 4: `BoxListExportManager` dùng chung `build_box_columns`

**Files:**
- Modify: `excel_automation/box_list_export_manager.py:224-226`, `excel_automation/box_list_export_manager.py:321-379`

**Interfaces:**
- Consumes: `build_box_columns` từ Task 2
- Produces: không có API mới; `_calculate_column_box_info` bị xoá

- [ ] **Step 1: Chạy test hiện có để có mốc so sánh**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_box_list_export_diagnostics.py -v`
Expected: PASS — ghi lại số test pass để đối chiếu sau khi sửa

- [ ] **Step 2: Xoá `_calculate_column_box_info` và gọi hàm chung**

Trong `excel_automation/box_list_export_manager.py`, thêm vào khối import ở đầu file:

```python
from excel_automation.box_column_scanner import build_box_columns
```

Xoá toàn bộ method `_calculate_column_box_info` (dòng 321-379).

Thay lời gọi ở dòng 224-226:

```python
        column_box_info = self._calculate_column_box_info(
            start_col, end_col, box_start_values, box_end_values, carton_count_values
        )
```

thành:

```python
        column_box_info = build_box_columns(
            start_col, end_col, box_start_values, box_end_values, carton_count_values
        )
```

- [ ] **Step 3: Chạy lại toàn bộ test**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/ -v`
Expected: PASS, cùng số test như Step 1, không có test nào mới fail

- [ ] **Step 4: Commit**

```bash
git add excel_automation/box_list_export_manager.py
git commit -m "refactor: box_list_export_manager dung chung build_box_columns"
```

---

## Task 5: `write_quantities_to_excel` nhận `column_map`

**Files:**
- Modify: `excel_automation/size_quantity_display_manager.py:54-114`
- Test: `tests/test_size_quantity_display_manager.py`

**Interfaces:**
- Consumes: không có
- Produces: `SizeQuantityDisplayManager.write_quantities_to_excel(excel_app, worksheet, selected_sizes: List[str], size_quantities: Dict[str, Optional[int]], current_quantities: Dict[str, Optional[int]], size_column: str, start_row: Optional[int] = None, end_row: Optional[int] = None, column_map: Optional[Dict[str, List[int]]] = None) -> int`

Luật chọn cột:
- `column_map` là `None` hoặc size không có trong map → `6 + position` (giữ nguyên hành vi cũ, không phá luồng import PDF)
- size có đúng 1 cột → ghi vào cột đó
- size có nhiều hơn 1 cột → bỏ qua, `logger.warning`

- [ ] **Step 1: Viết test thất bại**

Tạo `tests/test_size_quantity_display_manager.py`:

```python
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from tests.fakes import FakeSizeFilterConfig, FakeWorksheet


class RecordingWorksheet(FakeWorksheet):
    def __init__(self, cells, used_last_column: int = 38):
        super().__init__(cells, used_last_column)
        self.writes = {}

    def Cells(self, row: int, column: int):
        worksheet = self

        class RecordingCell:
            Row = row
            Column = column

            @property
            def Value(self):
                return worksheet.cells.get((row, column))

            @Value.setter
            def Value(self, value):
                worksheet.writes[(row, column)] = value
                worksheet.cells[(row, column)] = value

        return RecordingCell()


def make_excel_app():
    return SimpleNamespace(ScreenUpdating=True, Calculation=-4105)


def make_manager():
    from excel_automation.size_quantity_display_manager import SizeQuantityDisplayManager

    return SizeQuantityDisplayManager(FakeSizeFilterConfig())


class TestWriteQuantitiesColumnMap(unittest.TestCase):

    def _cells(self):
        cells = {}
        for row in range(19, 22):
            cells[(row, 1)] = f"r{row}"
        cells[(19, 6)] = "044"
        cells[(20, 6)] = "046"
        cells[(21, 6)] = "048"
        return cells

    def test_khong_co_column_map_giu_hanh_vi_theo_vi_tri(self):
        worksheet = RecordingWorksheet(self._cells())
        manager = make_manager()

        manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046"], {"044": 20, "046": 30}, {}, "F",
            start_row=19, end_row=21
        )

        self.assertEqual(worksheet.writes[(19, 7)], 20)
        self.assertEqual(worksheet.writes[(20, 8)], 30)

    def test_column_map_ghi_dung_cot_that(self):
        worksheet = RecordingWorksheet(self._cells())
        manager = make_manager()

        manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046"], {"044": 20, "046": 30}, {}, "F",
            start_row=19, end_row=21,
            column_map={"044": [7], "046": [12]}
        )

        self.assertEqual(worksheet.writes[(19, 7)], 20)
        self.assertEqual(worksheet.writes[(20, 12)], 30)
        self.assertNotIn((20, 8), worksheet.writes)

    def test_size_nhieu_cot_bi_bo_qua(self):
        worksheet = RecordingWorksheet(self._cells())
        manager = make_manager()

        written = manager.write_quantities_to_excel(
            make_excel_app(), worksheet,
            ["044", "046"], {"044": 20, "046": 30}, {}, "F",
            start_row=19, end_row=21,
            column_map={"044": [7], "046": [12, 13]}
        )

        self.assertEqual(worksheet.writes[(19, 7)], 20)
        self.assertNotIn((20, 12), worksheet.writes)
        self.assertNotIn((20, 13), worksheet.writes)
        self.assertEqual(written, 1)


if __name__ == '__main__':
    unittest.main()
```

- [ ] **Step 2: Chạy test để xác nhận thất bại**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_size_quantity_display_manager.py -v`
Expected: FAIL — `test_column_map_ghi_dung_cot_that` và `test_size_nhieu_cot_bi_bo_qua` báo `TypeError: write_quantities_to_excel() got an unexpected keyword argument 'column_map'`

- [ ] **Step 3: Viết implementation**

Trong `excel_automation/size_quantity_display_manager.py`, sửa signature `write_quantities_to_excel` (dòng 54-64) thêm tham số cuối:

```python
        end_row: Optional[int] = None,
        column_map: Optional[Dict[str, List[int]]] = None
    ) -> int:
```

Thay vòng lặp ở dòng 81-104 bằng:

```python
            for position, size in enumerate(selected_sizes, start=1):
                if size not in size_row_mapping:
                    logger.warning(f"Size {size} không tìm thấy trong mapping")
                    continue

                mapped_columns = column_map.get(size) if column_map else None

                if mapped_columns is None:
                    column_number = 6 + position
                elif len(mapped_columns) == 1:
                    column_number = mapped_columns[0]
                else:
                    logger.warning(
                        f"Size {size} trải trên {len(mapped_columns)} cột, "
                        f"bỏ qua để không ghi đè sai ô"
                    )
                    continue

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
```

- [ ] **Step 4: Chạy test để xác nhận pass**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_size_quantity_display_manager.py -v`
Expected: PASS 3/3

- [ ] **Step 5: Chạy toàn bộ test**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/ -v`
Expected: PASS toàn bộ

- [ ] **Step 6: Commit**

```bash
git add excel_automation/size_quantity_display_manager.py tests/test_size_quantity_display_manager.py
git commit -m "feat: write_quantities_to_excel nhan column_map de ghi dung cot that"
```

---

## Task 6: UI load lại sheet bằng scanner

**Files:**
- Modify: `ui/excel_realtime_controller.py:52-58` (state), `ui/excel_realtime_controller.py:753-792` (`_load_quantities_from_excel`), `ui/excel_realtime_controller.py:911` (auto-save), `ui/excel_realtime_controller.py:1142` (`_write_quantities_to_excel`), `ui/excel_realtime_controller.py:1494-1499` (import PDF), `ui/excel_realtime_controller.py:1683` (`_input_size_quantities`)

**Interfaces:**
- Consumes: `scan_box_columns`, `scan_size_columns`, `SizeLayout` từ Task 3; `column_map` của `write_quantities_to_excel` từ Task 5
- Produces: `self.size_column_map: Dict[str, List[int]]` trên `ExcelRealtimeController`

- [ ] **Step 1: Thêm state `size_column_map`**

Trong `__init__`, ngay sau dòng 52 (`self.quantity_entries: Dict[str, ttk.Entry] = {}`):

```python
        self.size_column_map: Dict[str, List[int]] = {}
```

- [ ] **Step 2: Thêm import scanner**

Thêm vào khối import ở đầu `ui/excel_realtime_controller.py`:

```python
from excel_automation.box_column_scanner import scan_box_columns, scan_size_columns
```

- [ ] **Step 3: Viết lại `_load_quantities_from_excel`**

Thay toàn bộ method ở dòng 753-792 bằng:

```python
    def _load_quantities_from_excel(self) -> None:
        if not self.com_manager or not self.available_sizes:
            return

        self.size_column_map = {}

        try:
            self.status_label.config(text="Đang đọc số liệu từ Excel...")
            self.root.update()

            try:
                used_range = self.com_manager.worksheet.UsedRange
                scan_end_column = used_range.Column + used_range.Columns.Count - 1
            except Exception as e:
                logger.warning(f"Không đọc được UsedRange, dùng mặc định 38 cột: {e}")
                scan_end_column = 38

            box_columns = scan_box_columns(
                self.com_manager.worksheet,
                start_col=7,
                end_col=max(scan_end_column, 7)
            )

            if not box_columns:
                self.status_label.config(
                    text=f"Đã quét {len(self.available_sizes)} sizes - Chưa có dải thùng"
                )
                logger.info("Không tìm thấy dải thùng nào, sheet chưa được xử lý")
                return

            layouts = scan_size_columns(
                self.com_manager.worksheet,
                self.config.get_column(),
                self.config.get_start_row(),
                self.com_manager.detect_end_row(),
                box_columns
            )

            loaded_count = 0
            multi_column_sizes = []

            for size, layout in layouts.items():
                if size not in self.checkboxes or size not in self.quantity_entries:
                    logger.warning(f"Size {size} có dữ liệu nhưng không có trên UI")
                    continue

                entry = self.quantity_entries[size]
                entry.delete(0, tk.END)
                entry.insert(0, str(layout.total_pcs))
                self.checkboxes[size].set(True)
                self.size_column_map[size] = layout.columns
                loaded_count += 1

                if len(layout.columns) > 1:
                    multi_column_sizes.append(size)

            if loaded_count > 0:
                status = f"Đã load {loaded_count} size từ Excel"
                if multi_column_sizes:
                    status += (
                        f" - {len(multi_column_sizes)} size trải nhiều cột "
                        f"({', '.join(multi_column_sizes)}), sửa trực tiếp trong Excel"
                    )
                self.status_label.config(text=status)
                self._update_box_count_display()
            else:
                self.status_label.config(
                    text=f"Đã quét {len(self.available_sizes)} sizes - Chưa có số liệu"
                )

            logger.info(
                f"Đã load {loaded_count} size từ Excel, "
                f"{len(box_columns)} cột thùng, "
                f"{len(multi_column_sizes)} size trải nhiều cột"
            )

        except Exception as e:
            logger.error(f"Lỗi khi load số liệu từ Excel: {e}")
            self.status_label.config(text="Lỗi khi đọc số liệu từ Excel")
```

- [ ] **Step 4: Truyền `column_map` vào 3 chỗ ghi**

Ở dòng 911 (`_perform_auto_save`), dòng 1142 (`_write_quantities_to_excel`), dòng 1683 (`_input_size_quantities`) — cả ba đang gọi `display_manager.write_quantities_to_excel(...)` với 6 tham số vị trí kết thúc bằng `self.config.get_column()`. Thêm tham số thứ 7 vào cả ba:

```python
                    self.config.get_column(),
                    column_map=self.size_column_map or None
                )
```

KHÔNG sửa lời gọi ở dòng 1516 (luồng import PDF) — luồng đó tự cấp phát layout mới.

- [ ] **Step 5: Xoá map khi import PDF**

Trong luồng import PDF, ngay trước dòng 1496 (`selected_sizes = [...]` trong `start_from <= 7`), thêm:

```python
                    self.size_column_map = {}
```

- [ ] **Step 6: Kiểm tra `excel_automation/` không bị nhiễm import UI**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -c "import ast,pathlib; [print(p) for p in pathlib.Path('excel_automation').glob('*.py') if 'tkinter' in p.read_text(encoding='utf-8')]"`
Expected: không in ra gì

- [ ] **Step 7: Kiểm tra file compile được**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m py_compile ui/excel_realtime_controller.py excel_automation/box_column_scanner.py excel_automation/size_quantity_display_manager.py excel_automation/box_list_export_manager.py`
Expected: không có output, exit code 0

- [ ] **Step 8: Chạy toàn bộ test**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/ -v`
Expected: PASS toàn bộ

- [ ] **Step 9: Commit**

```bash
git add ui/excel_realtime_controller.py
git commit -m "fix: load lai sheet tick dung size theo cot that thay vi 6+position"
```

---

## Task 7: Test hồi quy end-to-end trên layout sheet 9013501

**Files:**
- Test: `tests/test_reopen_export_completeness.py`

**Interfaces:**
- Consumes: `scan_box_columns`, `scan_size_columns` (Task 3); `BoxListExportManager.step_read_box_ranges` và `step_analyze_and_build_result` (đã có sẵn); `tests.fakes.FakeWorksheet`, `tests.fakes.FakeSizeFilterConfig`
- Produces: không có API mới

Test này dựng lại **đúng** layout sheet `9013501` của `6012 (1).xlsx`: 33 size ở cột F rows 19-51, trong đó 26 size có dữ liệu nằm ở cột G-AF (7-32), thùng 1-108. Cột AG/AH (33/34) có `From=109 > To=108`, cột AI (35) là `Tot QTY`.

- [ ] **Step 1: Viết test**

Tạo `tests/test_reopen_export_completeness.py`:

```python
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.box_column_scanner import scan_box_columns, scan_size_columns
from tests.fakes import FakeSizeFilterConfig, FakeWorksheet

SIZES_COT_F = [
    "044", "046", "048", "050", "052", "054", "056", "058", "060", "062",
    "064", "088", "092", "096", "100", "104", "108", "112", "116", "120",
    "124", "146", "148", "150", "152", "154", "156", "158", "162", "252",
    "254", "256", "260",
]

DU_LIEU_THAT = [
    ("044", 7, 1, 2, 20), ("046", 8, 3, 4, 20), ("048", 9, 5, 17, 130),
    ("050", 10, 18, 23, 60), ("052", 11, 24, 43, 200), ("054", 12, 44, 60, 170),
    ("056", 13, 61, 69, 90), ("058", 14, 70, 75, 60), ("060", 15, 76, 79, 40),
    ("062", 16, 80, 81, 20), ("092", 17, 82, 82, 10), ("096", 18, 83, 84, 20),
    ("100", 19, 85, 85, 10), ("104", 20, 86, 86, 10), ("112", 21, 87, 88, 20),
    ("116", 22, 89, 90, 20), ("146", 23, 91, 91, 10), ("148", 24, 92, 94, 30),
    ("150", 25, 95, 98, 40), ("152", 26, 99, 101, 30), ("154", 27, 102, 103, 20),
    ("156", 28, 104, 104, 10), ("158", 29, 105, 105, 10), ("254", 30, 106, 106, 10),
    ("256", 31, 107, 107, 10), ("260", 32, 108, 108, 10),
]


def dung_sheet_9013501() -> FakeWorksheet:
    cells = {}

    for offset, size in enumerate(SIZES_COT_F):
        row = 19 + offset
        cells[(row, 1)] = 9013501
        cells[(row, 6)] = size

    size_to_row = {size: 19 + i for i, size in enumerate(SIZES_COT_F)}

    for size, column, box_start, box_end, pcs in DU_LIEU_THAT:
        cells[(15, column)] = box_start
        cells[(16, column)] = box_end
        cells[(18, column)] = box_end - box_start + 1
        cells[(size_to_row[size], column)] = pcs

    cells[(15, 33)] = 109
    cells[(16, 33)] = 108
    cells[(18, 33)] = 0
    cells[(15, 34)] = 109
    cells[(16, 34)] = 108
    cells[(18, 34)] = 0

    cells[(15, 35)] = "Tot QTY"
    cells[(18, 35)] = 108
    cells[(16, 36)] = " (KG)"
    cells[(16, 37)] = " (KG)"

    for size, _, _, _, pcs in DU_LIEU_THAT:
        cells[(size_to_row[size], 35)] = pcs
    cells[(size_to_row["254"], 37)] = 11.8

    return FakeWorksheet(cells, used_last_column=37)


def make_manager():
    from excel_automation.box_list_export_config import BoxListExportConfig
    from excel_automation.box_list_export_manager import BoxListExportManager

    return BoxListExportManager(
        BoxListExportConfig(),
        FakeSizeFilterConfig(column="F", start_row=19, end_row=59)
    )


class TestMoLaiSheetDaXuLy(unittest.TestCase):

    def setUp(self):
        self.worksheet = dung_sheet_9013501()

    def test_scan_tim_du_26_size_co_du_lieu(self):
        box_columns = scan_box_columns(self.worksheet, start_col=7, end_col=37)
        layouts = scan_size_columns(self.worksheet, "F", 19, 51, box_columns)

        self.assertEqual(len(layouts), 26)

        for size in ["092", "096", "100", "104", "112", "116", "146", "148",
                     "150", "152", "154", "156", "158", "256", "260"]:
            self.assertIn(size, layouts, f"Size {size} bị bỏ sót")

    def test_scan_khong_tick_size_trong(self):
        box_columns = scan_box_columns(self.worksheet, start_col=7, end_col=37)
        layouts = scan_size_columns(self.worksheet, "F", 19, 51, box_columns)

        for size in ["064", "088", "108", "120", "124", "162", "252"]:
            self.assertNotIn(size, layouts, f"Size {size} không có dữ liệu mà vẫn được tick")

    def test_scan_doc_dung_so_pcs(self):
        box_columns = scan_box_columns(self.worksheet, start_col=7, end_col=37)
        layouts = scan_size_columns(self.worksheet, "F", 19, 51, box_columns)

        self.assertEqual(layouts["044"].total_pcs, 20)
        self.assertEqual(layouts["048"].total_pcs, 130)
        self.assertEqual(layouts["254"].total_pcs, 10)
        self.assertEqual(layouts["260"].total_pcs, 10)

    def test_xuat_du_108_thung(self):
        box_columns = scan_box_columns(self.worksheet, start_col=7, end_col=37)
        layouts = scan_size_columns(self.worksheet, "F", 19, 51, box_columns)
        selected_sizes = sorted(layouts.keys())

        manager = make_manager()
        box_ranges_dict = manager.step_read_box_ranges(self.worksheet, selected_sizes)
        result = manager.step_analyze_and_build_result(
            self.worksheet, self.worksheet, selected_sizes, box_ranges_dict, 10
        )

        self.assertTrue(result.success, result.error_message)
        self.assertEqual(result.total_boxes, 108)

        so_thung = set()
        for box_range in result.box_ranges:
            so_thung.update(box_range.get_box_numbers())
        self.assertEqual(so_thung, set(range(1, 109)))

    def test_luat_cu_6_cong_position_bi_thieu_thung(self):
        selected_sizes = []
        for offset, size in enumerate(SIZES_COT_F):
            row = 19 + offset
            column = 7 + offset
            if self.worksheet.cells.get((row, column)) is not None:
                selected_sizes.append(size)

        self.assertEqual(len(selected_sizes), 11)

        manager = make_manager()
        box_ranges_dict = manager.step_read_box_ranges(self.worksheet, selected_sizes)
        result = manager.step_analyze_and_build_result(
            self.worksheet, self.worksheet, selected_sizes, box_ranges_dict, 10
        )

        self.assertLess(result.total_boxes, 108)


if __name__ == '__main__':
    unittest.main()
```

Ghi chú về `test_luat_cu_6_cong_position_bi_thieu_thung`: luật cũ đọc ô `(row_size, 6 + position)`. Trong fake này bắt được đúng 11 size — `044`–`062` (10 size đầu tình cờ đúng vị trí) cộng `254` (position 31 → cột 37, trúng ô `11.8` của cột G.W.). Chúng phủ thùng 1–81 và thùng 106, tổng 82 thùng. Trên file thật con số là 13 size / 82 thùng vì cột `AI`/`AJ` có giá trị `0` ở dòng `162`/`252`; fake không dựng hai ô đó nên ra 11. Điểm cần khẳng định là luật cũ ra thiếu thùng.

- [ ] **Step 2: Chạy test**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/test_reopen_export_completeness.py -v`
Expected: PASS 5/5. Nếu `test_luat_cu_6_cong_position_bi_thieu_thung` fail ở `assertEqual(len(selected_sizes), 13)`, sửa con số cho khớp fake theo ghi chú trên rồi chạy lại.

- [ ] **Step 3: Chạy toàn bộ test**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/ -v`
Expected: PASS toàn bộ

- [ ] **Step 4: Commit**

```bash
git add tests/test_reopen_export_completeness.py
git commit -m "test: hoi quy xuat du 108 thung khi mo lai sheet 9013501"
```

---

## Task 8: Kiểm chứng thủ công trên file thật

**Files:** không sửa file nào

**Interfaces:**
- Consumes: toàn bộ Task 1-7
- Produces: không có

- [ ] **Step 1: Đóng Excel đang mở file `6012 (1).xlsx`**

Nếu còn file tạm `~$6012 (1).xlsx` ở thư mục gốc thì Excel vẫn đang mở file — đóng Excel trước.

- [ ] **Step 2: Chạy app**

Run: `C:\Users\duclvm\AppData\Local\miniconda3\python.exe excel_realtime_controller.py`

- [ ] **Step 3: Mở file và chọn sheet**

Bấm "📂 Chọn File Excel" → chọn `D:\DuAnMoi\PythonExcel\6012 (1).xlsx` → chọn sheet `9013501` trong combobox.

Expected: status bar hiện "Đã load 26 size từ Excel". Đếm số checkbox được tick = 26. Kiểm tra các size `092`, `096`, `100`, `104`, `112`, `116`, `146`, `148`, `150`, `152`, `154`, `156`, `158`, `256`, `260` đều được tick. `162` và `252` KHÔNG được tick.

Expected: ô số lượng của `044` = 20, `048` = 130, `260` = 10.

- [ ] **Step 4: Xuất danh sách thùng**

Bấm nút Xuất danh sách thùng.

Expected: sheet mới `6012 (1)_3501` được tạo; status bar báo tổng **108 thùng**; `validate_box_numbers` không báo thiếu thùng nào. Trên sheet mới, số thùng chạy liên tục 1→108.

- [ ] **Step 5: Kiểm tra log**

Mở file log mới nhất trong `logs/`.

Expected: có dòng `scan_box_columns: ... -> 26 cột thùng hợp lệ` và `scan_size_columns: ... 33 size trong sheet, 26 size có số lượng, 0 size trải nhiều cột`.

- [ ] **Step 6: Đóng app, KHÔNG lưu file thử nghiệm**

Đóng Excel, chọn không lưu để `6012 (1).xlsx` giữ nguyên (sheet mới tạo khi test chỉ là tạm).

- [ ] **Step 7: Commit (nếu có chỉnh sửa nhỏ phát sinh)**

```bash
git status --short
```

Nếu không có gì thay đổi thì bỏ qua bước commit.

---

## Self-Review

**Spec coverage:**

| Yêu cầu trong spec | Task |
|---|---|
| Module `box_column_scanner.py` với `scan_box_columns` / `scan_size_columns` | Task 2, 3 |
| Tách `_calculate_column_box_info` dùng chung | Task 4 |
| Ranh giới cột theo row 15/16 hợp lệ + thùng lẻ row 18 | Task 2 (`build_box_columns`) |
| Size nhiều cột → cộng dồn PCS | Task 3 (`scan_size_columns`), test `test_size_tren_nhieu_cot_duoc_cong_don` |
| `_load_quantities_from_excel` dùng scanner | Task 6 Step 3 |
| State `size_column_map`, xoá khi đổi sheet/file/import PDF | Task 6 Step 1, 3 (xoá đầu method — method này được gọi từ `_scan_sizes`, mà `_scan_sizes` chạy mỗi lần đổi sheet và mở file), Step 5 (import PDF) |
| `write_quantities_to_excel` nhận `column_map` | Task 5 |
| Truyền map vào 3 chỗ ghi, không đụng luồng import PDF | Task 6 Step 4 |
| Size nhiều cột → bỏ qua khi ghi + cảnh báo | Task 5 Step 3, Task 6 Step 3 (status bar) |
| `get_current_quantities` giữ nguyên | Không task nào sửa — đúng chủ ý |
| Bảng xử lý lỗi | Task 3 (log + trả rỗng), Task 6 Step 3 (try/except tổng, nhánh không có dải thùng) |
| Diagnostics ghi vào `logs/` | Task 3 (`logger.info` tổng kết), Task 8 Step 5 kiểm chứng |
| `tests/test_box_column_scanner.py` | Task 2, 3 |
| `tests/test_reopen_export_completeness.py` | Task 7 |
| Test `column_map` cho đường ghi | Task 5 |
| Kiểm chứng thủ công 108 thùng | Task 8 |
| Format output giữ nguyên 100% | Không task nào sửa `generate_header` / `split_into_columns` / `paste_and_format_to_excel` |

**Type consistency:** `SizeLayout` có `size`, `row`, `total_pcs`, `columns` — dùng nhất quán ở Task 3 (định nghĩa), Task 6 (`layout.total_pcs`, `layout.columns`), Task 7 (`layouts["044"].total_pcs`). `column_map` luôn là `Dict[str, List[int]]` ở Task 5 và Task 6. `build_box_columns` và `scan_box_columns` đều trả `Dict[int, Tuple[int, int]]`.

**Placeholder scan:** không có TBD/TODO; mọi step có code hoặc lệnh cụ thể.
