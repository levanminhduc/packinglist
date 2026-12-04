# System map
<!-- Bản đồ sống của hệ thống. Orchestrator đọc file này trước mọi việc có đụng tới contract.
     /brain-init dựng lần đầu; /go cập nhật khi đóng việc; /sync cập nhật theo các commit không đi qua /go.
     Giữ dạng bảng, mỗi mục một dòng. Lý do nằm ở DECISIONS.md, mẹo nằm ở KNOWLEDGE.md. -->

Status: READY
Last updated: 2026-12-04 by /go F-018
Synced at commit: 617645b

Ghi chú: sau F-012 repo chia hai nửa `csharp/` và `python/`; `data/`, `logs/`, `build_csharp.ps1` ở gốc. Dấu `?` = chưa đọc kỹ.

## Modules
| Module | Path | Trách nhiệm (1 dòng) | Owner |
|---|---|---|---|
| ui-csharp | csharp/ExcelController.UI/ | App WinForms chính: MainForm (5 khung AutoSize + SplitContainer size/thùng kéo được), Sections/ (mỗi vùng màn hình một file), Dialogs/, AppState, BusyGate, UiSettings | F-001..F-009, F-013, F-016 |
| ipc-csharp | csharp/ExcelController.Ipc/ | Transport JSON-RPC: MessageFraming, RpcClient, PythonSidecar (spawn process), BackendLocator (dev: `<gốc>/python`, `-m backend`) | F-010 |
| rpc-server | python/backend/rpc_server.py | Framing Content-Length (chịu được frame hỏng), vòng serve tách hàm nhỏ, ghi stdout có khóa (`make_sender`), main, logging xoay vòng 2 MB × 3 | F-010, F-014 |
| rpc-errors | python/backend/errors.py | RpcError, SIDECAR_VERSION | F-010 |
| com-worker | python/backend/com_worker.py | ComWorker: một luồng COM + retry khi Excel bận | F-010 |
| command-registry | python/backend/command_registry.py | Bảng tên lệnh RPC → method của ExcelSession; PROGRESS_METHODS, LONG_RUNNING_METHODS | F-010 |
| excel-session | python/backend/excel_session.py, python/backend/session/ | ExcelSession ghép từ mixin: core (trạng thái, bulk qua `bulk_mode`), workbook, sizes, quantity, box, pdf, config | F-001..F-009, F-014 |
| quantity-service | python/backend/quantity_service.py | Parse số lượng, đọc items-per-box (G18), tóm tắt thùng, `WriteTarget` + `build_allocation` + điều phối ghi cho auto-save và nhập PDF | F-004, F-014 |
| size-service | python/backend/size_service.py | Đọc layout cột thùng ↔ size của sheet (column_map, scan_ok) | F-003 |
| box-service | python/backend/box_service.py | Phiên xuất Box List theo bước, chạy lại được từ bước lỗi | F-006 |
| pdf-service | python/backend/pdf_service.py | Phiên import PO từ PDF theo bước (chèn dòng, PO, màu, số lượng, ẩn dòng) | F-007 |
| pdf-batch | python/backend/pdf_batch_service.py | Lô nhiều PDF: mỗi PDF một sheet copy từ sheet nguồn, tên theo PO (`unique_sheet_name`), dọn sheet, nhập PO, xuất thùng; lỗi từng PDF thành item, dựng `message` tổng kết; `check_batch_request` kiểm lô trước khi ghi; `style_mismatch` skip / import | F-017, F-018 |
| pdf-style-check | python/backend/pdf_style_check.py | Mã hàng của file Excel (dãy số đầu trong tên file), so với `style_code` của PDF, câu báo lệch mã, `check_batch` đọc trước cả lô | F-018 |
| com-manager | python/excel_automation/com/excel_com_manager.py | Điều khiển Excel sống qua COM: mở file (dùng lại workbook đang mở, không Close / Quit), sheet, quét size, ẩn/hiện dòng, chèn dòng/cột, `find_total_qty_column`, clear khối số lượng | F-001..F-003, F-014 |
| com-state | python/excel_automation/com/com_state.py | `bulk_mode` lồng được (nơi duy nhất gán ScreenUpdating / Calculation), `force_interactive`, `restore_state` | F-014 |
| quantity-writer | python/excel_automation/quantity/size_quantity_display_manager.py | Ghi ô số lượng theo size: chế độ thường (theo column_map hoặc vị trí, `None` = xóa ô) và chế độ phân thùng (kèm From/To Ctn dòng 15/16) | F-004, F-014 |
| carton-allocation | python/excel_automation/quantity/carton_allocation_calculator.py, box_column_planner.py | Tính thùng nguyên/thùng ghép và gán cột thùng ? | F-004 |
| box-columns | python/excel_automation/box/box_column_scanner.py | Quét dải thùng (dòng 15/16/18) và layout size theo cột ? | F-003, F-006 |
| box-export | python/excel_automation/box/box_list_export_manager.py, box_list_export_config.py | Đọc dải thùng, gộp size ghép, tạo sheet danh sách thùng, clipboard, kiểm tra thiếu số thùng | F-006 |
| po-color | python/excel_automation/po_color/po_update_manager.py, color_code_update_manager.py | Đọc/ghi PO (cột A) và mã màu (cột E) hàng loạt, phạm vi dòng theo cột size; chỉ còn dùng trong pdf.apply_import và get_header_info | F-005, F-014 |
| duplicates | python/excel_automation/sizes/duplicate_size_detector.py | Tìm và xóa dòng size trùng (xóa theo lô địa chỉ ≤ 255 ký tự, từ dưới lên) | F-008, F-014 |
| pdf | python/excel_automation/pdf/pdf_po_parser.py, pdf_text_extractor.py | Trích text PDF (pdfplumber / liteparse / OCR) và parse PO, màu (số 5–8 Article No.), mã hàng `style_code` (4 số đầu), size-số lượng; cache khóa theo `_PARSE_CACHE_VERSION` (3) | F-007, F-018 |
| configs | python/excel_automation/config/size_filter_config.py, dialog_config_manager.py, path_helper.py | Config JSON và đường dẫn 2 chế độ (script: gốc repo; exe: %APPDATA%/ExcelRealtimeController) | F-009 |
| sheet-utils | python/excel_automation/sheet_utils.py | normalize_size_value, get_size_sort_key, find_last_data_row, find_size_insert_row, đổi chữ cột ↔ số, chuẩn hóa giá trị Range của COM (`column_values`, `row_values`, `block_values` — nơi duy nhất `isinstance(x, tuple)`), `find_last_header_column` | F-012, F-014 |
| template-layout | python/excel_automation/template_layout.py | Hằng số dòng/cột template dùng chung: HEADER_FIRST_ROW / HEADER_LAST_ROW / HEADER_ROWS, BOX_START_ROW, BOX_END_ROW, CARTON_COUNT_ROW, ITEMS_PER_BOX_ROW/COLUMN, DEFAULT_SCAN_END_COLUMN, DEFAULT_BOX_START_COLUMN, TOT_QTY_LABELS | F-012, F-014 |
| settings | python/excel_automation/config/settings.py | Đọc .env (cấu hình OCR) | — |
| build | build_csharp.ps1, python/excel_backend.spec | PyInstaller (chạy trong python/, dist và build ở gốc) + dotnet publish, chép backend cạnh .exe | — |
| tests-py | python/tests/ | pytest/unittest với fake COM (fakes.py); fixtures/ chứa 6012.xlsx, Test.pdf; test_live_excel_e2e.py cần Excel thật | — |
| tests-cs | csharp/ExcelController.Ipc.Tests/, csharp/ExcelController.UI.Tests/ | xunit: RpcClient (hạn chờ, lệnh dài), framing, BusyGate (chờ gate), layout, SheetNameRules, lưu khi thoát, BackendContractTests (so với `COMMANDS` và `LONG_RUNNING_METHODS` bằng cách chạy Python) | — |

## Shared contracts
<!-- Bất cứ thứ gì nhiều chỗ cùng dùng. Sửa ở đây thì phải khai báo trong spec. -->

### HTTP APIs
Không có HTTP. Contract tương đương là JSON-RPC 2.0 qua stdin/stdout của sidecar (frame `Content-Length: N\r\n\r\n` + JSON UTF-8). Lỗi nghiệp vụ: `error.code = -32603`, `error.data = {code, step}`. Tên lệnh định nghĩa ở `python/backend/command_registry.py`, DTO phía C# ở `csharp/ExcelController.UI/Dto/SessionDto.cs`, đối chiếu bởi `csharp/ExcelController.UI.Tests/BackendContractTests.cs`.

| Method Path | Module | Defined by | Used by |
|---|---|---|---|
| session.open_file / switch_sheet / reload_sheets / copy_sheet / rename_sheet (lỗi `INVALID_SHEET_NAME`) / prepare_copied_sheet (+`warning`) / get_header_info | excel-session | command_registry | FileSection, SheetSection, CurrentInfoSection (get_header_info) |
| session.poll | excel-session | command_registry | MainForm (timer 3s) |
| session.detach / session.close (+`save_error` ở detach) | excel-session | command_registry | detach qua sidecar.shutdown; close không có UI gọi (ngoài phạm vi `BackendContractTests`) |
| size.scan / size.get_column_map / size.detect_duplicates / size.delete_duplicate_rows | excel-session, size-service, duplicates | command_registry | SizeListSection; SheetSection (sau copy sheet) |
| quantity.allocate (tóm tắt thùng, lưu items_per_box) / auto_save (ô trống của size đã tick = xóa ô) / read_items_per_box | quantity-service | command_registry | SizeListSection |
| box.export (progress, start_from) | box-service | command_registry | ActionsSection |
| pdf.parse {path, allow_style_mismatch} (+`style_code`, `workbook_style`, `style_mismatch`; lệch mã → `STYLE_MISMATCH`) / pdf.apply_import (progress, start_from; xóa số cũ trước khi ghi) | pdf-service, pdf-style-check | command_registry | ActionsSection |
| pdf.check_batch {paths} → {workbook_style, mismatched [{file_name, style_code}], matched_count, message} (không ghi Excel) | pdf-style-check | command_registry | ActionsSection (trước hộp xác nhận nhập lô) |
| pdf.import_batch {paths, source_sheet, style_mismatch: skip (mặc định) / import} (progress: step = vị trí PDF; trả items / done_count / failed_count / message / sheet_names / current_sheet) | pdf-batch | command_registry | ActionsSection |
| config.get / set (gộp rồi kiểm một lần) / get_last_dir / save_last_dir | configs | command_registry | FilterConfigSection, SizeFilterConfigDialog, FilePickerMemory |
| sidecar.ping / version / shutdown (+`save_error`) | rpc-server | command_registry.build_handlers | MainForm, BackendConnection |
| notification `progress` {token, step, total, label} | rpc-server | rpc_server.serve | RpcClient.ProgressReceived → StepProgressDialog |

Mã lỗi `data.code`: NO_WORKBOOK, EXCEL_GONE, WORKBOOK_GONE, COMMAND_FAILED, COM_BUSY, NO_SIZE_SELECTED, INVALID_SHEET_NAME, EXPORT_FAILED, EXPORT_STEP_FAILED, IMPORT_STEP_FAILED, UNKNOWN_CONFIG, STYLE_MISMATCH (F-018). Giao thức: `-32700` (frame / JSON hỏng), `-32600` (request không hợp lệ), `-32601` (lệnh lạ); request không có `id` không được phản hồi. Phía C# tự sinh: TIMEOUT, SIDECAR_GONE, SIDECAR_START_FAILED, BACKEND_NOT_FOUND, BAD_RESULT. Lệnh dài (không hạn chờ ở cả hai đầu): session.open_file, session.prepare_copied_sheet, box.export, pdf.apply_import, pdf.parse, pdf.import_batch, pdf.check_batch. `session.open_file` trả thêm `remembered_sheet` (F-017).

### Data (tables / collections)
Không có DB. Dữ liệu dùng chung là file config JSON và bố cục template packing list.

| Table | Key columns | Defined by | Written by | Read by |
|---|---|---|---|---|
| data/template_configs/size_filter_config.json | column, start_row, end_row, sheet_name | SizeFilterConfig | config.set | com-manager, quantity-writer, box-export, excel-session |
| data/template_configs/box_list_export_config.json | box_start_row, box_end_row, carton_count_row, po/color cell, max_rows_per_column, font | BoxListExportConfig | (tay) | box-export |
| data/template_configs/dialog_config.json | last_dirs | DialogConfigManager | config.save_last_dir | FilePickerMemory qua RPC |
| data/template_configs/dialog_config.json | copy_source_sheets {normcase(abspath(file)): sheet} | DialogConfigManager (get / save_copy_source_sheet) | session.copy_sheet, session.rename_sheet, pdf.import_batch | session.open_file (chuyển tới sheet đã nhớ) |
| UiSettings (C#) | Width, Height, Left, Top, Maximized, BoxInfoHeight (px logic 96 DPI, mặc định 170; `ClampBoxInfoHeight`) (file `ui_settings.json`) | csharp/ExcelController.UI/UiSettings.cs | MainForm | MainForm |
| Template packing list (sheet Excel) | dòng 14–18 header; 15/16 From/To Ctn; G18 công thức `/N` = pcs mỗi thùng; dữ liệu từ dòng 19; A = PO, E = màu, F = size (theo config), cột size + 1… = cột thùng; cột "Tot QTY" chặn cuối (tìm theo nhãn, không đoán); dòng "TOT QTY" ngay dưới size cuối | template_layout.py | com-manager, quantity-writer, po-color | mọi module COM |

### Events / queues / jobs
| Name | Producer | Consumers | Payload ref |
|---|---|---|---|
| Poll timer 3s | MainForm._pollTimer | session.poll → AppState.SetSizes / SetSheetNames | PollResult (SessionDto.cs) |
| Auto-save timer 10s (gate bận thì hẹn lại 1s; lỗi thì hẹn lại 10s; khi thoát chọn "Lưu" thì `FlushPendingEditsAsync` lưu ngay, chờ gate tối đa 15 s) | SizeListSection._autoSaveTimer | quantity.allocate rồi quantity.auto_save, qua `TryEnterQuiet` | AutoSaveResult |
| Summary timer 300 ms (gom lần gõ) | SizeListSection._summaryTimer | quantity.allocate qua `TryEnterQuiet` → IBoxSummaryView | BoxSummaryResult |
| progress notification | sidecar (lệnh trong PROGRESS_METHODS) | StepProgressDialog | ProgressEventArgs |
| AppState.SizesChanged / ConnectionChanged / HeaderChanged / … | AppState | Sections | AppState.cs |
| BusyGate.BusyChanged | BusyGate | MainForm.ApplyBusy → ISection.SetBusy | BusyGate.cs |

### Shared FE components / stores
| Name | Path | Defined by | Used by |
|---|---|---|---|
| AppState | csharp/ExcelController.UI/AppState.cs | ui-csharp | mọi Section |
| BusyGate (một gate chung cho cả app; `TryEnter`, `TryEnterQuiet`, `WaitEnterAsync(TimeSpan)`) | csharp/ExcelController.UI/BusyGate.cs | ui-csharp | MainForm, mọi Section |
| SectionContext / SectionBase (`RunGuardedAsync`, `RunGuardedWaitAsync` chờ gate 15 s) / ISection | csharp/ExcelController.UI/Sections/ | ui-csharp | mọi Section |
| ISizeSelection (+FlushPendingEditsAsync, +ResumeAutoSave), IBoxSummaryView | csharp/ExcelController.UI/Sections/ | ui-csharp | ActionsSection, SizeListSection, BoxInfoSection, MainForm |
| BackendConnection (`LongRunningMethods`, `ForClient` cho test, `ShutdownAsync` trả lỗi lưu) | csharp/ExcelController.UI/BackendConnection.cs | ui-csharp | MainForm, Sections, Dialogs |
| UiError (hiện qua UiMessage) | csharp/ExcelController.UI/UiError.cs | ui-csharp | Sections, Dialogs |
| UiTheme (màu, cỡ nút, padding, MonoFont) | csharp/ExcelController.UI/UiTheme.cs | ui-csharp (F-013) | mọi Section, Dialog |
| UiControls (Button/Caption/ValueLabel/Row/ToolTips, enum ButtonKind = Normal, Dialog; không còn kiểu nút chính) — nơi duy nhất `new Button` | csharp/ExcelController.UI/UiControls.cs | ui-csharp (F-013) | mọi Section, Dialog |
| UiMessage (Info/Warn/Error/Confirm/AskSaveOnExit/AskStyleMismatch) — nơi duy nhất gọi MessageBox / TaskDialog | csharp/ExcelController.UI/UiMessage.cs | ui-csharp (F-013) | Sections, Dialogs, MainForm |
| DialogBase (Body, ButtonBar, AddField, SetButtons; form AutoSize, AutoScaleMode.Dpi) | csharp/ExcelController.UI/Dialogs/DialogBase.cs | ui-csharp (F-013) | SheetRenameDialog, SizeFilterConfigDialog, StepProgressDialog |
| FilePickerMemory, StepProgressDialog (+ShowResult, +StartStep(int, string), +FailStep) | csharp/ExcelController.UI/Dialogs/ | ui-csharp | FileSection, ActionsSection |
| SheetNameRules.Validate (rỗng, > 31 ký tự, ký tự cấm, trùng tên) | csharp/ExcelController.UI/SheetNameRules.cs | ui-csharp (F-014) | SheetRenameDialog; backend kiểm lại và trả INVALID_SHEET_NAME |

## Architecture rules
- Hướng phụ thuộc: `csharp/ExcelController.UI` → `csharp/ExcelController.Ipc` → (process) → `python/backend/` → `python/excel_automation/`. Không đi ngược.
- `python/backend/` và `python/excel_automation/` không import tkinter hay UI (test canh quét đệ quy: python/tests/test_shared_config.py, python/tests/test_backend_packaging.py).
- Mọi lệnh COM chạy trên đúng một luồng (`ComWorker`); C# không gọi COM trực tiếp.
- Sidecar xử lý tuần tự từng request; stdout chỉ dành cho giao thức, log ra stderr và `logs/rpc_server.log`.
- UI C# không chứa nghiệp vụ: validate, tính thùng, dựng thông báo đều ở backend.
- Gán `ScreenUpdating` / `Calculation` chỉ trong `com/com_state.py`; chuẩn hóa giá trị Range của COM chỉ trong `sheet_utils.py`; số dòng / cột template chỉ trong `template_layout.py` (lệnh rg ở spec F-014 mục 8 canh).
- Luồng mở file không `Close` / `Quit` Excel hay workbook của người dùng (D-012).
- Thêm lệnh mới: method trong mixin phù hợp ở `python/backend/session/` + dòng trong `COMMANDS` + DTO trong `SessionDto.cs` + tên lệnh trong danh sách của `BackendContractTests`; lệnh chạy lâu thì thêm vào cả `LONG_RUNNING_METHODS` và `BackendConnection.LongRunningMethods`. Lệnh không còn UI gọi thì xóa (D-015).

## Glossary (thuật ngữ nghiệp vụ)
| Term | Meaning | Not to confuse with |
|---|---|---|
| Packing list | Sheet Excel theo template, mỗi dòng một size, mỗi cột G… một dải thùng | Box list |
| Box list | Sheet mới sinh ra, liệt kê số thùng theo từng size để in | Packing list |
| Size | Giá trị cột F, chuẩn hóa: số → 3 chữ số ("038"), số lẻ làm tròn lên, chữ giữ nguyên (XS…XXXL) | — |
| Cột thùng | Cột từ G tới trước "Tot QTY"; dòng 15/16 = From/To Ctn | Cột size (F) |
| From/To Ctn | Số thùng đầu/cuối của một cột thùng (dòng 15, 16) | Carton count (dòng 18) |
| Items per box | Số pcs một thùng, lấy từ số chia trong công thức ô G18 | Tot QTY |
| Thùng nguyên / thùng ghép | Thùng đủ pcs một size / thùng gom phần dư của nhiều size | Thùng lẻ (một size, chưa đủ pcs) |
| Allocation | Kết quả chia số lượng từng size thành thùng nguyên + thùng ghép | Ghi "thường" (mỗi size một ô) |
| column_map | size → danh sách cột thùng đang chứa số lượng của size đó trên sheet | size_row_mapping (size → dòng) |
| Sidecar | Process Python `python -m backend` / `excel_backend.exe` do app C# spawn | App tkinter cũ (đã xóa) |
| Mã hàng | Tên file Excel không đuôi | PO |
- Module Python mới phải có trong `hiddenimports` của `python/excel_backend.spec`.
