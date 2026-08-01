## 1. Nền backend Python — vận chuyển RPC

- [x] 1.1 Tạo `backend/__init__.py`, `backend/rpc_server.py` với vòng lặp đọc stdin, khung `Content-Length`, phân phối method, hình dạng phản hồi JSON-RPC 2.0
- [x] 1.2 Chuyển hướng `sys.stdout` sang stderr ngay khi khởi động; giữ handle stdout gốc riêng cho việc ghi giao thức
- [x] 1.3 Dựng luồng worker STA: `pythoncom.CoInitialize()`, hàng đợi lệnh, gửi kết quả về luồng đọc theo `id`
- [x] 1.4 Tách nhóm method không chạm COM (`sidecar.ping`, `sidecar.version`, `sidecar.shutdown`) để trả lời ngay trên luồng đọc — `sidecar.shutdown` chưa có, thêm khi C# cần ở nhóm 4
- [x] 1.5 Kênh notification `progress` mang `token` / `step` / `total` / `label`
- [x] 1.6 Chuẩn lỗi: `code` chuỗi ổn định + `message` tiếng Việt + `data.step` khi lỗi ở giữa thao tác nhiều bước
- [x] 1.7 Thoát khi stdin đóng, để sidecar không mồ côi khi C# bị kill
- [x] 1.8 Log ra `logs/rpc_server.log` bằng `logging.getLogger(__name__)` theo đúng khuôn project
- [x] 1.9 `tests/test_rpc_framing.py` — 18 test, gồm một test chạy tiến trình thật qua pipe thật

## 2. Kéo logic nghiệp vụ ra khỏi `ui/`

Làm trước tab Số Lượng. Chốt hành vi bằng test rồi mới đụng UI.

- [x] 2.1 `backend/quantity_service.py` — chuyển `_read_total_qty_from_excel` từ `ui/size_quantity_input_dialog.py:73`
- [x] 2.2 Chuyển `_extract_divisor_from_formula` (`size_quantity_input_dialog.py:109`) và `_extract_items_per_box` (`excel_realtime_controller.py:1875`) thành một `read_items_per_box` duy nhất — hai chỗ này đang đọc cùng ô `Cells(18,7)`
- [x] 2.3 Chuyển `_calculate_box_count` (`size_quantity_input_dialog.py:142`) và phần tính của `_update_box_count_display` (`excel_realtime_controller.py:1013`) thành `compute_box_summary`
- [x] 2.4 Chuyển `_validate_quantities` (`excel_realtime_controller.py:1110`) thành `validate_quantities`, trả về danh sách lỗi có mã thay vì bật messagebox
- [x] 2.5 Chuyển `_write_quantities_to_excel` (`excel_realtime_controller.py:1138`, 158 dòng) thành `write_quantities` — giữ cả hai nhánh phân bổ / ghi thẳng, và giữ nguyên từng chữ ba nhóm thông điệp tiếng Việt (đã ghi / bị bỏ qua / số liệu cũ)
- [x] 2.6 `backend/box_service.py` — gói `BoxListExportManager` thành chuỗi bước nối lại được, giữ hình dạng `start_from` của `run_export_steps`
- [x] 2.7 `tests/test_quantity_service.py` — phủ cả hai nhánh của `write_quantities`, size không có cột, số lượng âm, `items_per_box` không có công thức
- [x] 2.8 Đối chiếu: chạy cùng bộ dữ liệu qua đường tkinter cũ và qua service mới, xác nhận ô Excel ghi ra giống nhau — `tests/test_quantity_reconciliation.py` gọi thẳng `ExcelRealtimeController._write_quantities_to_excel` với `self` giả

Phát sinh khi làm 2.8: ghi số lượng không chỉ có một chỗ. Còn ba call site nữa dùng chung lõi ghi nhưng khác chính sách thông điệp — không có trong kế hoạch ban đầu.

- [x] 2.9 Tách `write_quantities` thành ba phần dùng lại được: `check_write_preconditions` (guard), `perform_write` (ghi), `render_write_message` (thông điệp) — giữ nguyên hành vi hiện tại, test đối chiếu phải vẫn xanh
- [x] 2.10 Phủ nốt ba call site còn lại bằng lõi chung: `_auto_save_quantities` (`excel_realtime_controller.py:900`, guard im lặng, chỉ đổi status), bước 7 của `run_write_steps` (`:1616`, không thông điệp, không `column_map`), `_input_size_quantities` (`:1718`, thông điệp không dấu, số lượng `None` hiển thị 'Đã xóa')
- [x] 2.11 Đối chiếu cả ba call site đó với lõi chung, cùng cách đã làm ở 2.8

## 3. Facade phiên Excel

- [x] 3.1 `backend/excel_session.py` — sở hữu `ExcelCOMManager`; không lệnh nào nhận hay trả con trỏ COM
- [x] 3.2 Lệnh workbook: `session.open_file`, `session.get_sheet_names`, `session.switch_sheet`, `session.reload_sheets`, `session.copy_sheet`, `session.rename_sheet`, `session.close`
- [x] 3.3 Lệnh size: `size.scan`, `size.get_column_map`, `size.hide_rows`, `size.show_all`, `size.detect_duplicates`, `size.delete_duplicate_rows`, `size.insert_missing_rows`
- [x] 3.4 Lệnh số lượng: `quantity.read_current`, `quantity.validate`, `quantity.write`, `quantity.read_items_per_box`, `quantity.compute_summary`, `quantity.allocate`
- [x] 3.5 Lệnh PO / màu: `po.get_current`, `po.update`, `po.validate`, `color.get_current`, `color.update`, `color.validate`
- [x] 3.6 Lệnh xuất thùng: `box.read_ranges`, `box.detect_combined`, `box.export` (nhiều bước, có tiến độ, nối lại được)
- [x] 3.7 Lệnh PDF: `pdf.parse`, `pdf.extract_text`, `pdf.apply_import` (nhiều bước, có tiến độ, nối lại được)
- [x] 3.8 Lệnh cấu hình: `config.get`, `config.set` cho `SizeFilterConfig`, `DialogConfigManager`, `BoxListExportConfig`
- [x] 3.9 Lệnh poll: `session.poll` trả về gộp một lần cả danh sách size lẫn danh sách sheet, cho hai đồng hồ 3 giây
- [x] 3.10 Lệnh header: `session.get_header_info` trả Mã Hàng / PO / Màu / tên file / sheet đang chọn
- [x] 3.11 Mã lỗi `NO_WORKBOOK` và `EXCEL_GONE`, kèm dọn state phiên khi COM hỏng
- [x] 3.12 Bọc `try/finally` khôi phục `ScreenUpdating` quanh mọi thao tác dài
- [x] 3.13 `tests/test_excel_session.py` với worksheet giả, tận dụng `tests/fakes.py` đang có

## 4. Nền C# — IPC và shell

- [x] 4.1 Tạo solution: `ExcelController.sln`, `ExcelController.Ipc/`, `ExcelController.UI/`, .NET 8, `net8.0-windows`
- [x] 4.2 `PythonSidecar.cs` — spawn tiến trình, khung `Content-Length`, đọc/ghi bất đồng bộ, tắt sạch, phát hiện tiến trình chết
- [x] 4.3 `RpcClient.cs` — `Task<T> CallAsync<T>(method, params)`, khớp `id`, timeout 120 giây, sự kiện `ProgressReceived`
- [x] 4.4 `RpcException.cs` — mang `code` và `message` tiếng Việt lên tận UI
- [x] 4.5 DTO cho mọi payload lệnh và kết quả, một file mỗi nhóm dưới `ExcelController.Ipc/Dto/`
- [x] 4.6 `BackendLocator.cs` — dev dùng `python backend/rpc_server.py`, đóng gói dùng `backend/excel_backend.exe`, báo lỗi tiếng Việt kèm đường dẫn đã tìm
- [x] 4.7 `AppState.cs` — state chia sẻ + sự kiện đổi trạng thái
- [x] 4.8 `ITabPage.cs` — `OnActivated`, `OnWorkbookChanged`, `OnSheetChanged`, `SetBusy(bool)`
- [x] 4.9 `BusyGate.cs` — cờ bận đơn; timer bỏ qua lần chạm khi bận
- [x] 4.10 `MainForm.cs` — host `TabControl`, đăng ký tab, thanh trạng thái, vòng đời sidecar, khôi phục geometry và tab cuối cùng
- [x] 4.11 `WorkbookHeaderControl.cs` — chọn file, combobox sheet, Reload, Copy Sheet, nhãn Mã Hàng / PO / Màu, chỉ báo kết nối
- [x] 4.12 Kiểm tay: mở app, mở file, đổi sheet, đóng app — xác nhận không còn tiến trình `python` nào sót lại

## 5. Tab Xuất Thùng — tab đầu tiên, dùng để kiểm kiến trúc

- [x] 5.1 `Tabs/ExportTab.cs` — layout viết tay, không designer, không `.resx`
- [x] 5.2 Nối vào `box.export` với hiển thị tiến độ theo từng bước
- [x] 5.3 Dialog tiến độ có nút thử lại từ bước bị lỗi
- [x] 5.4 Hiện bảng tổng kết: số thùng, danh sách size ghép, tên sheet đã tạo
- [x] 5.5 Đối chiếu với bản tkinter — `tests/test_box_reconciliation.py` lái thẳng `_export_box_list` với `self` giả, so chuỗi lời gọi Excel / thông điệp / status / bước thử lại. Vẫn nên kiểm tay một lần trên workbook thật.
- [x] 5.6 **Chốt kiến trúc:** nếu tiến độ, thử-lại, hay cổng bận có chỗ gượng, sửa nhóm 1 và 4 tại đây, trước khi làm bốn tab còn lại

## 6. Tab Lọc Size

- [x] 6.1 `Tabs/SizeFilterTab.cs` — danh sách checkbox cuộn được, chọn tất cả / bỏ chọn tất cả, số size đang chọn
- [x] 6.2 Nối `size.scan` và dựng lại checkbox, giữ nguyên lựa chọn của size vẫn còn
- [x] 6.3 Nút ẩn dòng ngay và hiện tất cả dòng, kèm số dòng bị tác động ở thanh trạng thái
- [x] 6.4 Timer auto-refresh 3 giây dùng `session.poll`, tôn trọng cổng bận
- [x] 6.5 Nút mở dialog cấu hình lọc
- [x] 6.6 Xử lý trùng size: gọi `size.detect_duplicates` sau khi copy sheet, hiện dialog xác nhận xóa

## 7. Tab PO & Màu

- [x] 7.1 `Tabs/PoColorTab.cs` — hiện PO và mã màu hiện tại, nút sửa
- [x] 7.2 Nối `po.update` và `color.update`, báo số dòng đã đổi
- [x] 7.3 Làm nổi nút khi có thay đổi chưa ghi, tắt nổi sau khi ghi
- [x] 7.4 Cập nhật nhãn trên header sau mỗi lần ghi

## 8. Tab Nhập PDF

- [x] 8.1 `Tabs/PdfImportTab.cs` — chọn file, nút parse, lưới xem trước
- [x] 8.2 Nối `pdf.parse` bất đồng bộ; giao diện vẫn thao tác được trong lúc parse
- [x] 8.3 Lưới xem trước PO / màu / số lượng theo size đọc từ PDF
- [x] 8.4 Nối `pdf.apply_import` nhiều bước, có tiến độ và thử lại từ giữa
- [x] 8.5 Nút đọc PDF thô, dùng lại luồng nền của `pdf_reader_dialog`

## 9. Tab Số Lượng — làm sau cùng, nặng nhất

- [x] 9.1 `Tabs/QuantityTab.cs` — lưới nhập theo size, dựng động theo danh sách size trong `AppState`
- [x] 9.2 Nối `quantity.read_current` khi tab được kích hoạt
- [x] 9.3 Timer auto-save 10 giây, đếm lại từ đầu mỗi lần gõ, tôn trọng cổng bận
- [x] 9.4 Bảng tổng: tổng số cái, số cái mỗi thùng, số thùng — từ `quantity.compute_summary`
- [x] 9.5 Bảng phân bổ thùng từ `quantity.allocate`
- [x] 9.6 Nút ghi vào Excel gọi `quantity.write`, hiện ba nhóm kết quả riêng (đã ghi / bị bỏ qua / số liệu cũ)
- [x] 9.7 Đối chiếu với bản tkinter — `tests/test_quantity_reconciliation.py`, 23 test lái thẳng bốn đường ghi của bản tkinter, đủ cả nhánh phân bổ lẫn ghi thẳng. Vẫn nên kiểm tay một lần trên workbook thật.

## 10. Dialog

Mỗi dialog một file dưới `ExcelController.UI/Dialogs/`, giữ nguyên nhãn tiếng Việt và thứ tự trường.

- [x] 10.1 `SizeQuantityInputDialog` — bỏ hẳn tham số `worksheet`, số liệu lấy qua RPC
- [x] 10.2 `PoUpdateDialog`, `ColorCodeUpdateDialog`
- [x] 10.3 `DuplicateSizeDialog`
- [x] 10.4 `SizeFilterConfigDialog`, `SettingsDialog`, `SizeFilterDialog`
- [x] 10.5 `PdfImportDialog`, `PdfReaderDialog`
- [x] 10.6 `CopySheetProgressDialog`, `BoxListExportProgressDialog`, `SheetRenameDialog`
- [x] 10.7 Ghi nhớ kích thước dialog qua `config.get` / `config.set` trên `DialogConfigManager`, dùng chung file config với bản tkinter

## 11. Đóng gói

- [x] 11.1 `excel_backend.spec` — không `tkinter`, không `ui.*` trong hiddenimports và datas
- [x] 11.2 Xác nhận thư mục build không có `tcl/`, `tk/`, `_tkinter.pyd`
- [x] 11.3 Bước build .NET publish, đặt backend vào `backend/` cạnh file `.exe`
- [x] 11.4 Xác nhận `path_helper.py` vẫn giải đúng `%APPDATA%/ExcelRealtimeController` khi chạy trong backend đã đóng gói
- [x] 11.5 Chạy exe đóng gói với PATH đã loại mọi đường dẫn Python và không có PYTHONHOME/CONDA_PREFIX — `ExcelController.UI.Tests/PackagedBackendTests.cs`. Chưa kiểm trên máy vật lý khác (thiếu VC++ redist là rủi ro còn lại).
- [x] 11.6 Cập nhật phần Commands trong `CLAUDE.md` với chuỗi build mới

## 12. Chuyển đổi và dọn dẹp

- [x] 12.1 Chạy song song: bản C# và bản tkinter cùng dùng được, dùng chung file config
- [x] 12.2 Đối chiếu trên workbook thật — `tests/test_live_excel_e2e.py`, 16 test chạy Excel COM thật trên bản sao workbook, phủ lệnh chính của cả năm tab. Phát hiện lỗi `sidecar.shutdown` tắt Excel của người dùng (đã sửa sang detach). Còn thiếu: bấm tay qua giao diện C#.
- [x] 12.3 Đã gỡ bản tkinter: 12 file app, sửa `ui/__init__.py` và nút mở app trong viewer (trỏ sang `ExcelRealtimeController.exe`). Bằng `scripts/retire_tkinter_app.py --apply`.
- [x] 12.4 Giữ lại `ui/excel_viewer_window.py`, `ui/ui_config.py` và những gì `excel_viewer.py` cần
- [x] 12.5 Đã gỡ 5 file test tkinter. Ba file có giá trị làm bằng chứng được lưu ở `archive/` kèm README.
