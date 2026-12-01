# Registry — mọi việc đã và đang làm
<!-- Mỗi việc một dòng. Orchestrator grep file này để tìm chồng chéo.
     ID:      F-NNN tính năng · B-NNN bug · M-NNN thay đổi thủ công do /sync ghi nhận
     Status:  DRAFT → APPROVED → IN_PROGRESS → DONE   |   STOPPED · FAIL · SUPERSEDED(by X) · DOC (spec chỉ giữ làm tài liệu)
              Người dùng duyệt bằng cách sửa dòng Status trong file spec; trạng thái trong file spec là trạng thái đúng.
     File:    đường dẫn tương đối trong .brain/, hoặc "(legacy)" / commit sha với M-
     Ví dụ:
     | F-001 | Đăng nhập | DONE | auth | +POST /auth/login, +users | features/F-001-login.md |
     | B-001 | Sai tổng tiền khi có giảm giá | DONE | order | — | bugs/B-001-wrong-total.md |
-->

| ID | Title | Status | Modules | Contracts added (+) / changed (~) | File |
|---|---|---|---|---|---|
| F-001 | Mở file Excel, bám vào Excel đang chạy, nhận biết file/Excel bị đóng | DONE | com-manager, excel-session, ui-csharp | +session.open_file, +session.poll, +session.detach, +session.close, +session.get_header_info | (legacy) |
| F-002 | Quản lý sheet: chọn, copy, đổi tên, dọn sheet vừa copy | DONE | com-manager, excel-session, ui-csharp | +session.get_sheet_names, +switch_sheet, +reload_sheets, +copy_sheet, +rename_sheet, +prepare_copied_sheet | (legacy) |
| F-003 | Quét size, ẩn/hiện dòng theo size chọn, chèn dòng size thiếu, đọc layout cột thùng | DONE | com-manager, size-service, box-columns | +size.scan, +size.get_column_map, +size.hide_rows, +size.show_all, +size.insert_missing_rows | (legacy) |
| F-004 | Nhập và ghi số lượng theo size, phân thùng nguyên/ghép, tự lưu sau 10s | DONE | quantity-service, quantity-writer, carton-allocation | +quantity.* (9 lệnh) | (legacy) |
| F-005 | Cập nhật PO và mã màu hàng loạt | DONE | po-color | +po.*, +color.* | (legacy) |
| F-006 | Xuất Box List ra sheet mới + clipboard, kiểm tra thiếu số thùng, chạy lại từ bước lỗi | DONE | box-service, box-export | +box.read_ranges, +box.export | (legacy) |
| F-007 | Đọc PDF PO (text/OCR/liteparse) và import PO, màu, size-số lượng vào sheet | DONE | pdf-service, pdf | +pdf.parse, +pdf.extract_text, +pdf.check_ocr, +pdf.apply_import | (legacy) |
| F-008 | Phát hiện và xóa dòng size trùng sau khi copy sheet | DONE | duplicates | +size.detect_duplicates, +size.delete_duplicate_rows | (legacy) |
| F-009 | Cấu hình cột/dòng size, nhớ kích thước dialog và thư mục chọn file gần nhất | DONE | configs, ui-csharp | +config.* (6 lệnh), +size_filter_config.json, +dialog_config.json | (legacy) |
| F-010 | Thay UI tkinter bằng C# WinForms + sidecar Python JSON-RPC (merge vào main 2026-12-01, PR #1) | DONE | ui-csharp, ipc-csharp, rpc-server, command-registry, build | +giao thức JSON-RPC stdio, +sidecar.ping/version/shutdown, +progress | (legacy) |
| F-011 | Viewer Excel chỉ đọc + validation (tkinter) | SUPERSEDED(by F-012) | viewer-tk, generic-excel | — | (legacy) |
| F-012 | Tái cấu trúc thư mục (csharp/ + python/), xóa code cũ, chia gói con, không đổi hành vi | DONE | mọi module Python, ipc-csharp, build, tests | ~BackendLocator (dev path, owner F-010), ~excel_backend.spec, ~build_csharp.ps1, ~đường dẫn import Python (gói con), +excel_automation.template_layout, +backend/session/, +backend/errors.py, +backend/com_worker.py, −viewer-tk, −generic-excel, −cli-scripts | features/F-012-tai-cau-truc-thu-muc.md |
| F-013 | Dọn và đồng bộ UI WinForms: xóa 7 nút ẩn + 3 dialog chết, nền style chung, quy tắc phản hồi, chỉ báo lưu tự động, layout AutoSize/DPI | DONE | ui-csharp, tests-cs | +UiTheme, +UiControls, +UiMessage, +DialogBase, ~SectionBase (+OnUiThread, +UseAutoHeight), ~AppState (+HeaderChanged), ~ActionsSection, ~ISizeSelection (−StopAutoSave, +DiscardPendingEdits), ~StepProgressDialog, ~UiError, ~SessionDto, ~UiSettings, ~BackendContractTests, −SizeQuantityInputDialog, −PdfReaderDialog, −TextInputDialog | features/F-013-don-va-dong-bo-ui.md |
