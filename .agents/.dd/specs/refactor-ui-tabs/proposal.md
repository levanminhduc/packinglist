## Why

`ui/excel_realtime_controller.py` hiện là 2317 dòng / 60 method / 93KB, giữ toàn bộ state của app trong một `__init__` duy nhất (37 thuộc tính). Cửa sổ chính **không có tab**: 6 `LabelFrame` xếp chồng dọc (File Excel → Chọn Sheet → Cấu hình Lọc → Thông Tin Hiện Tại → hàng nút action → Chọn Sizes), mọi chức năng hiển thị cùng lúc. Thêm một chức năng = thêm dòng vào đúng file đó.

Ba đường ranh giới đang bị cắt sai, và đây là lý do phải xử lý trước khi dựng UI mới:

1. **UI giữ COM state.** ~40 chỗ trong controller truyền `com_manager.worksheet`, `.excel_app`, `.workbook` thẳng vào manager làm tham số. `SizeQuantityInputDialog.__init__` cũng nhận `worksheet: CDispatch`. Không con trỏ COM nào qua được ranh giới tiến trình, nên C# không thể gọi các manager theo cách UI Python đang gọi.
2. **Logic nghiệp vụ nằm trong UI.** `_write_quantities_to_excel` (158 dòng), `_extract_items_per_box` (đọc `Cells(18,7).Formula`), `_validate_quantities`, `_update_box_count_display`, cộng `_read_total_qty_from_excel` / `_extract_divisor_from_formula` / `_calculate_box_count` trong `size_quantity_input_dialog.py`. Chỗ này không dịch sang C# được — nó là quy tắc nghiệp vụ dệt may, và nó chạm COM.
3. **Không có API phẳng.** `excel_automation/` sạch (0 import tkinter) nhưng chữ ký method của nó nhận COM object, không phải dữ liệu. Nó là thư viện, chưa phải service.

`excel_viewer.py` và `main.py` không nằm trong thay đổi này.

## What Changes

Dựng WinForms shell + tab, dựng cầu RPC, và dựng lớp facade Python để cầu RPC có thứ để gọi. `excel_automation/` **không đổi một dòng nào** — facade bọc lên trên nó.

**Phía Python (thêm mới, không sửa cũ):**
- `backend/rpc_server.py` — vòng lặp JSON-RPC 2.0 trên stdio, khung `Content-Length`, chạy trên một luồng STA duy nhất giữ apartment COM.
- `backend/excel_session.py` — facade sở hữu `ExcelCOMManager` và mọi state COM; phơi ra ~35 lệnh nhận/trả JSON thuần.
- `backend/quantity_service.py`, `backend/box_service.py` — nơi nhận logic nghiệp vụ kéo xuống từ `ui/`.

**Phía C# (mới):**
- `ExcelController.Ipc/` — `PythonSidecar` (spawn, khung, gọi, hủy, notification), `RpcClient`, DTO.
- `ExcelController.UI/` — `MainForm` + `WorkbookHeaderControl` luôn hiện + 5 `UserControl` tab, **mỗi tab đúng một file `.cs`**, cộng 14 dialog.

**Ranh giới tab** (không phải bản sao 1-1 của layout cũ — layout cũ không có tab):

| Tab | File | Gom từ |
|---|---|---|
| Lọc Size | `SizeFilterTab.cs` | `_scan_sizes`, checkbox, `_hide_rows_realtime`, `_show_all_rows`, `_open_config_settings`, auto-refresh sizes |
| Số Lượng | `QuantityTab.cs` | `_load_quantities_from_excel`, `_on_quantity_changed`, auto-save, `_update_box_count_display`, `_update_allocation_display`, `_write_quantities_to_excel` |
| PO & Màu | `PoColorTab.cs` | `_update_po`, `_update_color_code`, highlight nút |
| Nhập PDF | `PdfImportTab.cs` | `_import_po_from_pdf`, `_execute_import`, `_apply_imported_sizes`, `_open_pdf_reader` |
| Xuất Thùng | `ExportTab.cs` | `_export_box_list` |

File Excel, chọn sheet, Reload, Copy Sheet và bảng Mã Hàng / PO / Màu **không thành tab** — chúng là điều kiện tiên quyết của cả 5 tab, nên nằm ở thanh header luôn hiện phía trên `TabControl`.

## Capabilities

### New Capabilities
- `python-rpc-bridge`: giao thức và vòng đời tiến trình giữa C# và Python — khung message, tuần tự hóa yêu cầu trên luồng STA, notification tiến độ, hủy, sidecar chết/hồi phục.
- `excel-session-facade`: API phẳng phía Python sở hữu toàn bộ state COM và phơi thao tác Excel bằng dữ liệu JSON thuần, gồm cả logic nghiệp vụ kéo từ `ui/` xuống.
- `winforms-shell`: cửa sổ chính, thanh header workbook, `TabControl`, trạng thái chia sẻ giữa các tab, vòng đời app và lưu geometry.
- `ui-tabs`: hợp đồng chung cho mọi tab và hành vi từng tab; ràng buộc một tab = một file.
- `packaging-deployment`: đóng gói backend bằng PyInstaller, nhúng vào bản build C#, phát hiện đường dẫn ở cả chế độ dev lẫn `.exe`.

### Modified Capabilities
Không có. `excel_automation/` giữ nguyên hành vi; thay đổi này chỉ thêm lớp mới bên trên nó.

## Impact

**Code mới:** `backend/` (Python, ~1200 dòng), `ExcelController.Ipc/` + `ExcelController.UI/` (C#, ~4000 dòng).

**Code không đổi:** cả 25 module trong `excel_automation/`, `config/`, `data/`, 17/19 file test.

**Code cuối cùng sẽ bỏ:** `ui/` (16 file, 5836 dòng) và `excel_realtime_controller.py` — nhưng chỉ sau khi bản C# chạy song song ổn. `excel_viewer.py` vẫn dùng `ui/excel_viewer_window.py`, nên `ui/` không xóa sạch được.

**Test:** `tests/test_box_list_export_progress_dialog.py` và `tests/test_copy_sheet_progress_dialog.py` bám tkinter — chúng sẽ đứng yên cho tới khi `ui/` bị bỏ. Thêm test mới cho `backend/` ở tầng Python.

**Build:** `excel_realtime_controller.spec` được thay bằng `excel_backend.spec` (bỏ `tkinter`, bỏ `ui.*` khỏi hiddenimports/datas). Thêm chuỗi build .NET 8.

**Phụ thuộc mới:** .NET 8 SDK trên máy dev. Không thêm package Python nào.
