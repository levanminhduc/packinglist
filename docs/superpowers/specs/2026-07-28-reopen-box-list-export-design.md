# Xuất danh sách thùng khi mở lại sheet đã xử lý

## Vấn đề

Workflow đầy đủ là: mở file Excel → chọn sheet → copy sheet → import PDF → xác nhận size → xuất danh sách thùng. Khi làm liền mạch thì kết quả đúng.

Nhưng khi mở lại một sheet **đã xử lý xong** để xuất lại danh sách thùng, kết quả bị thiếu thùng.

### Đo trên `6012 (1).xlsx` / sheet `9013501`

Dữ liệu trong sheet đủ: 26 size có số lượng, nằm ở cột G→AF, phủ kín thùng 1→108.

Khi mở lại, chỉ **13/26** size được tick (và 2 size bị tick sai), dẫn tới xuất ra chỉ **82/108 thùng**.

- Size bị bỏ sót: `092, 096, 100, 104, 112, 116, 146, 148, 150, 152, 154, 156, 158, 256, 260`
- Size bị tick nhầm: `162`, `252` (không có dữ liệu)
- Thùng bị mất: 82–105, 107, 108

### Nguyên nhân

`_load_quantities_from_excel()` (`ui/excel_realtime_controller.py:753`) gọi `SizeQuantityDisplayManager.get_current_quantities()`, hàm này map size → cột **theo vị trí**:

```python
for position, size in enumerate(selected_sizes, start=1):
    column_number = 6 + position    # size_quantity_display_manager.py:152-153
```

Quy ước này chỉ đúng ngay sau khi vừa allocate lần đầu. Khi mở lại, hàm nhận vào `available_sizes` — **toàn bộ 33 size ở cột F, kể cả size không có dữ liệu**. Từ size trống đầu tiên (`064`) trở đi, mọi cột đều lệch:

| Size | Cột thật | Cột theo `6 + position` | Kết quả |
|---|---|---|---|
| `044`…`062` | G…P | G…P | tick đúng |
| `064` (trống) | – | Q | bắt đầu lệch |
| `092` | Q (=10) | S → rỗng | không tick → **mất thùng** |
| `254` | AD (=10) | AK (=11.8, cột N.W.) | tick sai qty |
| `162`, `252` (trống) | – | AI/AJ (=0) | tick thừa |

Bản thân `BoxListExportManager` đọc đúng — nó quét cả hàng của size. Lỗi nằm gọn ở bước tick lại checkbox.

## Nguyên nhân sâu hơn: hai nguồn sự thật

Hệ thống hiện có ba luật xác định "size này nằm ở cột nào":

| Nơi | Luật | Dùng cho |
|---|---|---|
| `write_allocated_quantities_to_excel` | cấp phát tuần tự từ G: thùng nguyên trước, rồi thùng ghép | ghi khi import PDF |
| `get_current_quantities` / `write_quantities_to_excel` | `6 + position` trong danh sách truyền vào | đọc lại + ghi tay/auto-save |
| `BoxListExportManager._calculate_column_box_info` | dò row 15/16/18 → cột nào có dải thùng hợp lệ | xuất danh sách thùng |

Hai luật đầu là **suy đoán**, luật thứ ba **đọc từ dữ liệu thật**. Giải pháp: cho tất cả cùng dùng luật thứ ba.

## Kiến trúc

Thêm module thuần `excel_automation/box_column_scanner.py`:

```
scan_box_columns(worksheet, box_start_row, box_end_row, carton_count_row, scan_end_column)
    -> Dict[int, Tuple[int, int]]        # cột -> (thùng đầu, thùng cuối)

scan_size_columns(worksheet, size_column, start_row, end_row, box_columns)
    -> Dict[str, SizeLayout]             # size -> (total_pcs, [các cột])
```

- `scan_box_columns` là phần logic đang nằm trong `BoxListExportManager._calculate_column_box_info` (dòng 321-379), tách ra dùng chung — bao gồm cả luật thùng lẻ (row 18 có giá trị trong khoảng 0–1 → gán thùng cuối+1).
- `BoxListExportManager` gọi lại module này thay cho hàm riêng, xoá trùng lặp — UI và bước Xuất không bao giờ lệch nhau.
- Module không import tkinter, test được bằng `FakeWorksheet` sẵn có trong `tests/test_box_list_export_diagnostics.py`.

Đọc theo batch: 3 COM call cho row 15/16/18, 1 call cho cột size, 1 call cho cả khối dữ liệu — giữ đúng tinh thần tối ưu COM đã làm ở `2026-03-29-box-list-export-optimization-design.md`.

### Ranh giới cột

Chỉ nhận cột có row 15 (From Ctn) và row 16 (To Ctn) là số và `0 < From <= To`, cộng thêm cột thùng lẻ theo row 18. Các cột tổng ở cuối (AI = Tot QTY, AJ = N.W., AK = G.W.) tự bị loại vì row 15/16 là chữ hoặc rỗng — không cần dò nhãn tiếng Anh, không cần thêm cấu hình.

### Size nằm trên nhiều cột

Một size **có thể** chiếm 2 cột: 1 cột thùng nguyên + 1 cột thùng ghép (`write_allocated_quantities_to_excel` dòng 268-306 cấp phát cột riêng cho `combined_cartons`). Sheet `9013501` không có thùng ghép nhưng sheet khác sẽ có.

Ô nhập số lượng trên UI mang đơn vị PCS, nên khi mở lại **cộng dồn PCS qua tất cả các cột** của size — đúng bằng con số PDF ban đầu.

## Luồng dữ liệu

### A. Mở lại sheet — `_load_quantities_from_excel()`

Thay `get_current_quantities(ws, self.available_sizes, ...)` bằng:

```python
box_columns = scan_box_columns(ws, 15, 16, 18, scan_end)
layouts     = scan_size_columns(ws, 'F', 19, end_row, box_columns)

for size, layout in layouts.items():
    checkboxes[size].set(True)
    quantity_entries[size].insert(0, str(layout.total_pcs))
self.size_column_map = {size: layout.columns for size, layout in layouts.items()}
```

Kết quả trên `9013501`: tick 26/26 size, ô nhập hiện đúng PCS (`044`→20, `048`→130, `260`→10), không còn tick nhầm `162`/`252`.

`self.size_column_map: Dict[str, List[int]]` là state mới trên controller, khởi tạo `{}` ở `__init__`, xoá khi đổi sheet, mở file khác, hoặc import PDF mới (import PDF tự cấp phát lại layout nên map cũ vô nghĩa).

### B. Xuất danh sách thùng

Không sửa gì. `_export_box_list` lấy `selected_sizes` từ checkbox — nay đã đúng nên tự động ra đủ 108 thùng.

### C. Ghi số lượng — tôn trọng cột thật

`write_quantities_to_excel()` thêm tham số `column_map: Optional[Dict[str, List[int]]] = None`:

```python
cols = column_map.get(size) if column_map else None
if cols is None:      column_number = 6 + position     # giữ nguyên hành vi cũ
elif len(cols) == 1:  column_number = cols[0]          # ghi đúng ô đang có dữ liệu
else:                 bỏ qua + cảnh báo                # size trải nhiều cột
```

Ba nơi truyền `self.size_column_map` vào: `_perform_auto_save` (dòng 858), `_write_quantities_to_excel` (1053), `_input_size_quantities` (1594).

Luồng import PDF (`write_allocated_quantities_to_excel`) không đụng tới — nó tự cấp phát layout mới.

Nhánh `len(cols) > 1`: sửa tổng PCS bằng tay là mơ hồ vì không biết chia lại vào cột nào. Bỏ qua size đó, log cảnh báo, status bar hiện *"Size 92 trải trên nhiều cột — sửa trực tiếp trong Excel hoặc import lại PDF"*. Các size khác vẫn ghi bình thường.

Lý do cần thay đổi này: sau khi sửa, mở lại sheet sẽ tick đúng 26 size; nếu người dùng sửa tay một ô, auto-save (10s) sẽ ghi theo `6 + position`. Với `9013501` thì trùng khớp nên vô hại, nhưng với sheet có thùng ghép thì layout thật lệch → ghi đè sai ô.

Lưu ý: bản thân việc load không kích hoạt auto-save — `var.set()` và `entry.insert()` không bắn callback. Chỉ khi gõ tay.

### D. Không đụng tới

`get_current_quantities()` giữ nguyên (vẫn dùng ở luồng import PDF để biết ô nào cần xoá) — chỉ thôi không dùng nó ở bước load lại.

## Xử lý lỗi

| Tình huống | Hành vi |
|---|---|
| Không đọc được row 15/16/18 | `logger.warning`, trả map cột rỗng → không tick size nào, status bar báo "Không đọc được dải thùng — sheet chưa có dữ liệu?" |
| `scan_box_columns` rỗng nhưng cột F có size | Không phải lỗi — sheet mới copy, chưa import PDF. Giữ nguyên trạng thái, không cảnh báo |
| Ô số lượng không parse được (`'abc'`, `#REF!`) | Bỏ qua ô đó, `logger.warning`, không tick |
| Giá trị lẻ như `11.8` từ cột N.W. | Không xảy ra nữa — cột N.W. không có dải thùng hợp lệ ở row 15/16 nên bị loại từ đầu |
| Size trùng ở nhiều dòng cột F | Lấy dòng đầu tiên, giống `_get_size_row_mapping` hiện tại |

`scan_box_columns` và `scan_size_columns` không raise — trả rỗng và log. Chỉ `_load_quantities_from_excel` bọc try/except tổng, giữ nguyên như hiện nay.

Bổ sung `last_diagnostics` cho scanner (số cột thùng hợp lệ, số size tìm thấy, tổng thùng) ghi vào `logs/` — cùng kiểu với `read_box_ranges` đang có, để lần sau chẩn đoán không phải mô phỏng lại bằng tay.

## Kiểm thử

### `tests/test_box_column_scanner.py` (mới)

Dùng `FakeWorksheet` sẵn có:

1. `scan_box_columns` nhận đúng G–AF, loại AG/AH (`From=109 > To=108`) và AI/AJ/AK (row 15 là chữ)
2. Cột thùng lẻ: `carton_count` = 0.4 → gán thùng `max+1`
3. `scan_size_columns` bỏ qua size không có ô nào > 0 (`064`, `088`, `108`, `120`, `124`, `162`, `252`)
4. Size trải 2 cột → `total_pcs` là tổng, `columns` có 2 phần tử
5. Row 15/16 rỗng → trả `{}`, không raise

### `tests/test_reopen_export_completeness.py` (mới)

Test hồi quy dựng lại đúng layout sheet `9013501` (26 size, cột G–AF, thùng 1–108):

- `scan_size_columns` phải ra đúng 26 size, có mặt `092, 096, 100, 104, 112, 116, 146, 148, 150, 152, 154, 156, 158, 256, 260`
- Đưa 26 size đó qua `step_read_box_ranges` + `step_analyze_and_build_result` → `total_boxes == 108`, không hụt thùng nào
- Test đối chứng: chạy luật cũ `6 + position` trên 33 size → chỉ ra 13 size / 82 thùng, khẳng định test bắt đúng bug

### `tests/test_size_quantity_display_manager.py` (bổ sung)

- `write_quantities_to_excel` với `column_map` ghi đúng cột thật
- `column_map=None` giữ nguyên hành vi `6 + position`, không phá luồng import PDF
- Size nhiều cột thì bỏ qua và không ghi

### Kiểm chứng thủ công

Mở `6012 (1).xlsx` → sheet `9013501` → xác nhận tick 26 size → Xuất danh sách thùng → `validate_box_numbers` báo đủ 1–108, không thiếu thùng nào.

Chạy test bằng `C:\Users\duclvm\AppData\Local\miniconda3\python.exe -m pytest tests/ -v`.

## Phạm vi thay đổi

- `excel_automation/box_column_scanner.py` — file mới
- `excel_automation/box_list_export_manager.py` — thay `_calculate_column_box_info` bằng module chung
- `excel_automation/size_quantity_display_manager.py` — thêm `column_map` cho `write_quantities_to_excel`
- `ui/excel_realtime_controller.py` — `_load_quantities_from_excel` dùng scanner, thêm state `size_column_map`, truyền vào 3 chỗ ghi
- `tests/test_box_column_scanner.py`, `tests/test_reopen_export_completeness.py` — file mới
- `tests/test_size_quantity_display_manager.py` — bổ sung ca kiểm thử

Format output của danh sách thùng giữ nguyên 100%.
