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
- [ ] (bug?) Ghi theo allocation cũ: chế độ phân thùng bỏ qua số lượng gửi kèm, trong khi `quantity.allocate` bị bỏ qua khi gate bận và nút Ghi không gọi lại allocate — python/backend/quantity_service.py:257, csharp/ExcelController.UI/Sections/SizeListSection.cs:261, ActionsSection.cs:217 · audit · 2026-12-01
- [ ] (bug?) Auto-save dừng timer rồi mới xin gate; gate bận thì mất lượt lưu, không hẹn lại — csharp/ExcelController.UI/Sections/SizeListSection.cs:285 · audit · 2026-12-01
- [ ] (bug?) Mở file lỗi thì `Quit()` cả Excel với `DisplayAlerts=False`; mở file thứ hai đóng file trước với `SaveChanges=False` — python/excel_automation/com/excel_com_manager.py:99,799 · audit · 2026-12-01
- [ ] (bug?) Import PDF lên sheet đã có số không xóa số cũ trước khi ghi — python/backend/pdf_service.py:61, python/backend/quantity_service.py:439 · audit · 2026-12-01
- [ ] (bug?) Chế độ ghi thường chọn cột theo thứ tự size đang chọn (6 + position) — python/excel_automation/quantity/size_quantity_display_manager.py:93 · audit · 2026-12-01
- [ ] (bug?) `scan_sizes` ghi vào sheet (làm tròn size lẻ) và bị poll gọi mỗi 3s — python/excel_automation/com/excel_com_manager.py:243, python/backend/session/ (dòng cũ excel_session.py:622) · audit · 2026-12-01
- [ ] (bug?) Chọn "Lưu" khi thoát: lỗi Save bị nuốt ở cả hai đầu, timeout 10s — csharp/ExcelController.UI/BackendConnection.cs:44, python/backend/session/ (dòng cũ excel_session.py:636) · audit · 2026-12-01

## Độ bền
- [ ] (bug?) Timeout C# 120s cho mọi lệnh so với Python không giới hạn cho lệnh dài; job bị bỏ vẫn chạy và `progress` ghi stdout không lock — csharp/ExcelController.Ipc/RpcClient.cs:32, python/backend/rpc_server.py, com_worker.py (dòng cũ rpc_server.py:64,185,201) · audit · 2026-12-01
- [ ] (bug?) `serve` văng khi frame thiếu Content-Length, request thiếu `id` hoặc body không phải object — python/backend/rpc_server.py, com_worker.py (dòng cũ rpc_server.py:134,228) · audit · 2026-12-01
- [ ] (debt) Sidecar chết thì phải mở lại app; bị kill giữa bulk có thể để Excel ở ScreenUpdating=False / Calculation Manual — csharp/ExcelController.Ipc/RpcClient.cs:190, PythonSidecar.cs:154 · audit · 2026-12-01
- [ ] (bug?) Tên sheet Box List `{file}_{PO4}` quá 31 ký tự: `Name` lỗi sau `Add()`, để lại sheet rỗng mỗi lần thử — python/excel_automation/box/box_list_export_manager.py:509 · audit · 2026-12-01
- [ ] (bug?) `copy_to_clipboard` thiếu `finally CloseClipboard`; kết quả False bị bỏ qua — python/excel_automation/box/box_list_export_manager.py:550, python/backend/box_service.py:134 · audit · 2026-12-01
- [ ] (bug?) `config.set` phụ thuộc thứ tự key và lưu dở khi key sau bị từ chối — python/backend/session/ (dòng cũ excel_session.py:573) · audit · 2026-12-01
- [ ] (bug?) Xóa dòng trùng nối địa chỉ thành một chuỗi Range, quá 255 ký tự là lỗi — python/excel_automation/sizes/duplicate_size_detector.py:84 · audit · 2026-12-01
- [ ] (bug?) `_detect_protected_column` chỉ dò tới cột 52, mặc định 51; sheet nhiều hơn ~45 cột thùng bị cắt — python/excel_automation/com/excel_com_manager.py:663 · audit · 2026-12-01
- [ ] (nit) `Task.Delay(_timeout)` trong `CallAsync` không được hủy khi lệnh xong — csharp/ExcelController.Ipc/RpcClient.cs:70 · audit · 2026-12-01
- [ ] (nit) `validate_quantities` nhận "+5" nhưng `parse_quantities` bỏ — python/backend/quantity_service.py:102,127 · audit · 2026-12-01

## Cấu trúc
- [ ] (debt) Gom giả định template (dòng/cột viết cứng ở ≥ 6 module) vào một lớp layout duy nhất đọc từ config — xem KNOWLEDGE [template] · audit · 2026-12-01
- [ ] (debt) Một cơ chế bulk duy nhất: bỏ `ExcelSession.bulk`, toggle trong `box_service`, và kiểu thủ công trong `clear_quantity_columns` / `format_header_row_no_decimal`; làm `bulk_mode` lồng nhau được — python/excel_automation/com/com_state.py, python/backend/session/ (dòng cũ excel_session.py:153) · audit · 2026-12-01
- [x] (debt) Gộp 6–7 bản đổi chữ cột ↔ số và hơn 10 chỗ chuẩn hóa tuple COM về utils — python/excel_automation/com/excel_com_manager.py:775, python/excel_automation/box/box_list_export_manager.py:881-901, python/excel_automation/quantity/size_quantity_display_manager.py:327, python/excel_automation/po_color/po_update_manager.py:62 · audit · 2026-12-01 · xong F-012 (phần đổi cột; phần chuẩn hóa tuple COM tách thành mục mới)
- [ ] (debt) Đoạn dựng danh sách dòng "SIZE …" lặp 3 lần; `export_box_list` một phát và `step_read_box_ranges` là code thừa ? — python/excel_automation/box/box_list_export_manager.py:537,586,734,765 · audit · 2026-12-01
- [ ] (debt) Lớp config không đồng nhất (copy nông, DialogConfigManager không merge mặc định); vị trí cửa sổ lưu ở 2 nơi — python/excel_automation/config/size_filter_config.py:35, python/excel_automation/config/dialog_config_manager.py:66, csharp/ExcelController.UI/UiSettings.cs · audit · 2026-12-01
- [ ] (debt) `BoxListExportConfig.size_column` / `size_data_start_row` bị bỏ qua, chỉ cảnh báo — python/excel_automation/box/box_list_export_manager.py:177 · audit · 2026-12-01
- [x] (debt) `RpcError` và `SIDECAR_VERSION` nằm trong tầng transport; `domain_errors` bọc không đều giữa các handler — python/backend/rpc_server.py, com_worker.py (dòng cũ rpc_server.py:117,) python/backend/session/ (dòng cũ excel_session.py:261,320,446) · audit · 2026-12-01 · xong F-012 (phần tách file; `domain_errors` tách thành mục mới)
- [ ] (debt) Size trùng: box-export lấy dòng cuối, quantity-writer lấy dòng đầu — python/excel_automation/box/box_list_export_manager.py:230, python/excel_automation/quantity/size_quantity_display_manager.py:117 · audit · 2026-12-01
- [ ] (nit) `_build_union_range` ghi "fallback từng cell" nhưng không có fallback; vòng batch vô nghĩa — python/excel_automation/box/box_list_export_manager.py:798 · audit · 2026-12-01
- [ ] (nit) Log lẫn tiếng Việt có dấu và không dấu — python/excel_automation/quantity/size_quantity_display_manager.py:425-479 · audit · 2026-12-01

## Code chết và vệ sinh repo
- [x] (debt) Module legacy sidecar không dùng: processor.py, pdf_reader.py (không ai import); reader, writer, formatter, validator, validation_rules, size_filter (chỉ script rời / viewer) — python/excel_automation/ · audit · 2026-12-01 · xong F-012
- [x] (debt) `main.py` + scripts/batch_process, daily_report, data_import là khung CLI chung; scripts/retire_tkinter_app.py là script một lần; `test_excel_viewer_validation.py`, `test_validation_import.py` nằm lạc ở gốc — gốc repo, scripts/ · audit · 2026-12-01 · xong F-012
- [x] (debt) `python/excel_backend.spec` đóng gói module chết và xlrd/xlwt/xlutils — python/excel_backend.spec:33-67 · audit · 2026-12-01 · xong F-012
- [x] (debt) python/requirements.txt có fastexcel, python-calamine, xlrd, xlwt, xlutils không được import — python/requirements.txt · audit · 2026-12-01 · xong F-012
- [x] (debt) Gỡ file dữ liệu khách khỏi git và chặn `*.xlsx` / `*.pdf` ở gốc trong .gitignore — `git ls-files` · audit · 2026-12-01 · xong F-012
- [x] (doc) CLAUDE.md mô tả app tkinter đã xóa là app chính (entry point, lệnh build, "Main UI Module") — CLAUDE.md · audit · 2026-12-01 · xong F-012
- [x] (doc) 6 file .md ở gốc và 38 file trong docs/superpowers + .agents trái quy ước "không tạo markdown" — gốc repo · audit · 2026-12-01 · xong F-012 (xóa 7 file; docs/superpowers, .agents, README.md, kehoachpackinglist.md giữ theo quyết định của người dùng)
- [x] (test) 6 test fail trên working tree (`read_total_qty`, `_detect_scan_end_column`) — python/tests/test_quantity_service.py, python/tests/test_size_service.py, python/tests/test_excel_session.py:704 · audit · 2026-12-01 · xong F-012
- [ ] (test) Chưa có test cho po_update_manager và color_code_update_manager — python/excel_automation/ · audit · 2026-12-01
- [ ] (debt) Chưa có cấu hình lint/format/typecheck cho Python và C# — gốc repo · audit · 2026-12-01

## Từ F-012
- [ ] (debt) Hơn 10 chỗ chuẩn hóa tuple COM về một hàm trong sheet_utils — python/excel_automation/ · F-012 (tách từ mục audit) · 2026-12-01
- [ ] (debt) `domain_errors` bọc không đều giữa các handler — python/backend/session/ · F-012 (tách từ mục audit) · 2026-12-01
- [ ] (debt) Literal 7 và 38 làm mặc định `scan_col_start` / `scan_col_end`, chưa dùng hằng số template_layout — python/excel_automation/box/box_list_export_manager.py:683 · F-012 S7 · 2026-12-01
- [ ] (nit) `ExcelCOMManager._column_letter_to_number` / `_number_to_column_letter` chỉ còn là delegate vì test gọi trực tiếp; sửa test rồi bỏ — python/tests/test_excel_com_manager.py:18,138,316 · F-012 S7 · 2026-12-01
- [ ] (test) FakeSheet (test_quantity_service) và FakeQuantitySheet (test_excel_session) gần trùng nhau và trùng một phần fakes.FakeWorksheet — python/tests/ · F-012 S1 · 2026-12-01
- [ ] (test) `test_backend_packaging` chỉ đối chiếu danh sách module backend viết cứng; `excel_automation.quantity.box_column_planner` thiếu trong hiddenimports (PyInstaller vẫn tự tìm thấy) — python/excel_backend.spec · F-012 verifier · 2026-12-01
- [ ] (bug?) Chạy `test_live_excel_e2e.py` in ra faulthandler dump `Windows fatal exception 0x80010108` (COM disconnected) dù 16 test pass; chưa rõ có từ trước F-012 không — python/tests/test_live_excel_e2e.py · F-012 runner · 2026-12-01
- [ ] (doc) README.md còn mô tả `main.py`, `scripts/` và cấu trúc cũ — README.md:54-146 · F-012 S8 · 2026-12-01
- [ ] (debt) `.env.example` còn ~15 biến không ai đọc (`DATA_*_DIR`, `LOG_*`, `EXCEL_ENGINE`, `AUTO_BACKUP`…) — .env.example:2-35 · F-012 verifier · 2026-12-01
- [ ] (debt) Pillow không được import trực tiếp (pdf2image, pytesseract, pdfplumber kéo theo) — python/requirements.txt · F-012 verifier · 2026-12-01
