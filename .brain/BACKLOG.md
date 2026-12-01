# Backlog — thấy rồi nhưng chưa làm
<!-- Nguồn: dòng NOTICED của agent, NITS của verifier, Open items trong báo cáo, ý tưởng của bạn.
     Mỗi mục: - [ ] (loại) mô tả — path:line · nguồn · ngày        loại: debt | bug? | idea | nit | test | doc
     Xong hoặc bỏ: đổi [ ] thành [x] kèm ID đã xử lý, hoặc "wontfix: lý do". /sync dọn các mục [x] cũ hơn 30 ngày.
     Agent KHÔNG tự lấy việc từ đây. Chỉ làm khi bạn yêu cầu, ví dụ: /do làm các mục debt của module auth
     Ví dụ:
     - [ ] (debt) OrderService.calcTotal lặp logic với InvoiceService — src/order/service.ts:120 · F-012 verifier · 2026-11-14
-->

Nguồn chung: đợt đánh giá toàn diện 2026-12-01 (đọc code, chưa tái hiện trên Excel thật).

## Sai số liệu / mất dữ liệu
- [ ] (bug?) Ghi theo allocation cũ: chế độ phân thùng bỏ qua số lượng gửi kèm, trong khi `quantity.allocate` bị bỏ qua khi gate bận và nút Ghi không gọi lại allocate — backend/quantity_service.py:257, ExcelController.UI/Sections/SizeListSection.cs:261, ActionsSection.cs:217 · audit · 2026-12-01
- [ ] (bug?) Auto-save dừng timer rồi mới xin gate; gate bận thì mất lượt lưu, không hẹn lại — ExcelController.UI/Sections/SizeListSection.cs:285 · audit · 2026-12-01
- [ ] (bug?) Mở file lỗi thì `Quit()` cả Excel với `DisplayAlerts=False`; mở file thứ hai đóng file trước với `SaveChanges=False` — excel_automation/excel_com_manager.py:99,799 · audit · 2026-12-01
- [ ] (bug?) Import PDF lên sheet đã có số không xóa số cũ trước khi ghi — backend/pdf_service.py:61, backend/quantity_service.py:439 · audit · 2026-12-01
- [ ] (bug?) Chế độ ghi thường chọn cột theo thứ tự size đang chọn (6 + position) — excel_automation/size_quantity_display_manager.py:93 · audit · 2026-12-01
- [ ] (bug?) `scan_sizes` ghi vào sheet (làm tròn size lẻ) và bị poll gọi mỗi 3s — excel_automation/excel_com_manager.py:243, backend/excel_session.py:622 · audit · 2026-12-01
- [ ] (bug?) Chọn "Lưu" khi thoát: lỗi Save bị nuốt ở cả hai đầu, timeout 10s — ExcelController.UI/BackendConnection.cs:44, backend/excel_session.py:636 · audit · 2026-12-01

## Độ bền
- [ ] (bug?) Timeout C# 120s cho mọi lệnh so với Python không giới hạn cho lệnh dài; job bị bỏ vẫn chạy và `progress` ghi stdout không lock — ExcelController.Ipc/RpcClient.cs:32, backend/rpc_server.py:64,185,201 · audit · 2026-12-01
- [ ] (bug?) `serve` văng khi frame thiếu Content-Length, request thiếu `id` hoặc body không phải object — backend/rpc_server.py:134,228 · audit · 2026-12-01
- [ ] (debt) Sidecar chết thì phải mở lại app; bị kill giữa bulk có thể để Excel ở ScreenUpdating=False / Calculation Manual — ExcelController.Ipc/RpcClient.cs:190, PythonSidecar.cs:154 · audit · 2026-12-01
- [ ] (bug?) Tên sheet Box List `{file}_{PO4}` quá 31 ký tự: `Name` lỗi sau `Add()`, để lại sheet rỗng mỗi lần thử — excel_automation/box_list_export_manager.py:509 · audit · 2026-12-01
- [ ] (bug?) `copy_to_clipboard` thiếu `finally CloseClipboard`; kết quả False bị bỏ qua — excel_automation/box_list_export_manager.py:550, backend/box_service.py:134 · audit · 2026-12-01
- [ ] (bug?) `config.set` phụ thuộc thứ tự key và lưu dở khi key sau bị từ chối — backend/excel_session.py:573 · audit · 2026-12-01
- [ ] (bug?) Xóa dòng trùng nối địa chỉ thành một chuỗi Range, quá 255 ký tự là lỗi — excel_automation/duplicate_size_detector.py:84 · audit · 2026-12-01
- [ ] (bug?) `_detect_protected_column` chỉ dò tới cột 52, mặc định 51; sheet nhiều hơn ~45 cột thùng bị cắt — excel_automation/excel_com_manager.py:663 · audit · 2026-12-01
- [ ] (nit) `Task.Delay(_timeout)` trong `CallAsync` không được hủy khi lệnh xong — ExcelController.Ipc/RpcClient.cs:70 · audit · 2026-12-01
- [ ] (nit) `validate_quantities` nhận "+5" nhưng `parse_quantities` bỏ — backend/quantity_service.py:102,127 · audit · 2026-12-01

## Cấu trúc
- [ ] (debt) Gom giả định template (dòng/cột viết cứng ở ≥ 6 module) vào một lớp layout duy nhất đọc từ config — xem KNOWLEDGE [template] · audit · 2026-12-01
- [ ] (debt) Một cơ chế bulk duy nhất: bỏ `ExcelSession.bulk`, toggle trong `box_service`, và kiểu thủ công trong `clear_quantity_columns` / `format_header_row_no_decimal`; làm `bulk_mode` lồng nhau được — excel_automation/com_state.py, backend/excel_session.py:153 · audit · 2026-12-01
- [ ] (debt) Gộp 6–7 bản đổi chữ cột ↔ số và hơn 10 chỗ chuẩn hóa tuple COM về utils — excel_com_manager.py:775, box_list_export_manager.py:881-901, size_quantity_display_manager.py:327, po_update_manager.py:62 · audit · 2026-12-01
- [ ] (debt) Đoạn dựng danh sách dòng "SIZE …" lặp 3 lần; `export_box_list` một phát và `step_read_box_ranges` là code thừa ? — excel_automation/box_list_export_manager.py:537,586,734,765 · audit · 2026-12-01
- [ ] (debt) Lớp config không đồng nhất (copy nông, DialogConfigManager không merge mặc định); vị trí cửa sổ lưu ở 3 nơi — size_filter_config.py:35, dialog_config_manager.py:66, ui/ui_config.py:65, ExcelController.UI/UiSettings.cs · audit · 2026-12-01
- [ ] (debt) `BoxListExportConfig.size_column` / `size_data_start_row` bị bỏ qua, chỉ cảnh báo — excel_automation/box_list_export_manager.py:177 · audit · 2026-12-01
- [ ] (debt) `RpcError` và `SIDECAR_VERSION` nằm trong tầng transport; `domain_errors` bọc không đều giữa các handler — backend/rpc_server.py:117, backend/excel_session.py:261,320,446 · audit · 2026-12-01
- [ ] (debt) Size trùng: box-export lấy dòng cuối, quantity-writer lấy dòng đầu — box_list_export_manager.py:230, size_quantity_display_manager.py:117 · audit · 2026-12-01
- [ ] (nit) `_build_union_range` ghi "fallback từng cell" nhưng không có fallback; vòng batch vô nghĩa — excel_automation/box_list_export_manager.py:798 · audit · 2026-12-01
- [ ] (nit) Log lẫn tiếng Việt có dấu và không dấu — excel_automation/size_quantity_display_manager.py:425-479 · audit · 2026-12-01

## Code chết và vệ sinh repo
- [ ] (debt) Module legacy sidecar không dùng: processor.py, pdf_reader.py (không ai import); reader, writer, formatter, validator, validation_rules, size_filter (chỉ script rời / viewer) — excel_automation/ · audit · 2026-12-01
- [ ] (debt) `main.py` + scripts/batch_process, daily_report, data_import là khung CLI chung; scripts/retire_tkinter_app.py là script một lần; `test_excel_viewer_validation.py`, `test_validation_import.py` nằm lạc ở gốc — gốc repo, scripts/ · audit · 2026-12-01
- [ ] (debt) `excel_backend.spec` đóng gói module chết và xlrd/xlwt/xlutils — excel_backend.spec:33-67 · audit · 2026-12-01
- [ ] (debt) requirements.txt có fastexcel, python-calamine, xlrd, xlwt, xlutils không được import — requirements.txt · audit · 2026-12-01
- [ ] (debt) Gỡ file dữ liệu khách khỏi git và chặn `*.xlsx` / `*.pdf` ở gốc trong .gitignore — `git ls-files` · audit · 2026-12-01
- [ ] (doc) CLAUDE.md mô tả app tkinter đã xóa là app chính (entry point, lệnh build, "Main UI Module") — CLAUDE.md · audit · 2026-12-01
- [ ] (doc) 6 file .md ở gốc và 38 file trong docs/superpowers + .agents trái quy ước "không tạo markdown" — gốc repo · audit · 2026-12-01
- [ ] (test) 6 test fail trên working tree (`read_total_qty`, `_detect_scan_end_column`) — tests/test_quantity_service.py, tests/test_size_service.py, tests/test_excel_session.py:704 · audit · 2026-12-01
- [ ] (test) Chưa có test cho po_update_manager và color_code_update_manager — excel_automation/ · audit · 2026-12-01
- [ ] (debt) Chưa có cấu hình lint/format/typecheck cho Python và C# — gốc repo · audit · 2026-12-01
