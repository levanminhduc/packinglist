# System map
<!-- Bản đồ sống của hệ thống. Orchestrator đọc file này trước mọi việc có đụng tới contract.
     /brain-init dựng lần đầu; /go cập nhật khi đóng việc; /sync cập nhật theo các commit không đi qua /go.
     Giữ dạng bảng, mỗi mục một dòng. Lý do nằm ở DECISIONS.md, mẹo nằm ở KNOWLEDGE.md. -->

Status: READY
Last updated: 2026-12-01 by /go F-013
Synced at commit: da5e7ba

Ghi chú: sau F-012 repo chia hai nửa `csharp/` và `python/`; `data/`, `logs/`, `build_csharp.ps1` ở gốc. Dấu `?` = chưa đọc kỹ.

## Modules
| Module | Path | Trách nhiệm (1 dòng) | Owner |
|---|---|---|---|
| ui-csharp | csharp/ExcelController.UI/ | App WinForms chính: MainForm, Sections/ (mỗi vùng màn hình một file), Dialogs/, AppState, BusyGate, UiSettings | F-001..F-009 |
| ipc-csharp | csharp/ExcelController.Ipc/ | Transport JSON-RPC: MessageFraming, RpcClient, PythonSidecar (spawn process), BackendLocator (dev: `<gốc>/python`, `-m backend`) | F-010 |
| rpc-server | python/backend/rpc_server.py | Framing Content-Length, vòng serve, main, logging | F-010 |
| rpc-errors | python/backend/errors.py | RpcError, SIDECAR_VERSION | F-010 |
| com-worker | python/backend/com_worker.py | ComWorker: một luồng COM + retry khi Excel bận | F-010 |
| command-registry | python/backend/command_registry.py | Bảng tên lệnh RPC → method của ExcelSession; PROGRESS_METHODS, LONG_RUNNING_METHODS | F-010 |
| excel-session | python/backend/excel_session.py, python/backend/session/ | ExcelSession ghép từ mixin: core (trạng thái, bulk), workbook, sizes, quantity, po_color, box, pdf, config | F-001..F-009 |
| quantity-service | python/backend/quantity_service.py | Validate/parse số lượng, đọc items-per-box (G18) và Tot QTY, điều phối ghi số lượng, dựng thông báo | F-004 |
| size-service | python/backend/size_service.py | Đọc layout cột thùng ↔ size của sheet (column_map, scan_ok) | F-003 |
| box-service | python/backend/box_service.py | Phiên xuất Box List theo bước, chạy lại được từ bước lỗi | F-006 |
| pdf-service | python/backend/pdf_service.py | Phiên import PO từ PDF theo bước (chèn dòng, PO, màu, số lượng, ẩn dòng) | F-007 |
| com-manager | python/excel_automation/com/excel_com_manager.py | Điều khiển Excel sống qua COM: mở file, sheet, quét size, ẩn/hiện dòng, chèn dòng/cột, clear | F-001..F-003 |
| com-state | python/excel_automation/com/com_state.py | `bulk_mode` (ScreenUpdating/Calculation), `force_interactive`, `restore_state` | — |
| quantity-writer | python/excel_automation/quantity/size_quantity_display_manager.py | Đọc/ghi ô số lượng theo size (chế độ thường và chế độ phân thùng) | F-004 |
| carton-allocation | python/excel_automation/quantity/carton_allocation_calculator.py, box_column_planner.py | Tính thùng nguyên/thùng ghép và gán cột thùng ? | F-004 |
| box-columns | python/excel_automation/box/box_column_scanner.py | Quét dải thùng (dòng 15/16/18) và layout size theo cột ? | F-003, F-006 |
| box-export | python/excel_automation/box/box_list_export_manager.py, box_list_export_config.py | Đọc dải thùng, gộp size ghép, tạo sheet danh sách thùng, clipboard, kiểm tra thiếu số thùng | F-006 |
| po-color | python/excel_automation/po_color/po_update_manager.py, color_code_update_manager.py | Đọc/ghi PO (cột A) và mã màu (cột E) hàng loạt | F-005 |
| duplicates | python/excel_automation/sizes/duplicate_size_detector.py | Tìm và xóa dòng size trùng | F-008 |
| pdf | python/excel_automation/pdf/pdf_po_parser.py, pdf_text_extractor.py | Trích text PDF (pdfplumber / liteparse / OCR) và parse PO, màu, size-số lượng ? | F-007 |
| configs | python/excel_automation/config/size_filter_config.py, dialog_config_manager.py, path_helper.py | Config JSON và đường dẫn 2 chế độ (script: gốc repo; exe: %APPDATA%/ExcelRealtimeController) | F-009 |
| sheet-utils | python/excel_automation/sheet_utils.py | normalize_size_value, get_size_sort_key, find_last_data_row, find_size_insert_row, đổi chữ cột ↔ số (bản duy nhất) | F-012 |
| template-layout | python/excel_automation/template_layout.py | 6 hằng số dòng/cột template dùng chung (BOX_START_ROW, BOX_END_ROW, ITEMS_PER_BOX_ROW/COLUMN, DEFAULT_SCAN_END_COLUMN, DEFAULT_BOX_START_COLUMN) | F-012 |
| settings | python/excel_automation/config/settings.py | Đọc .env (cấu hình OCR) | — |
| build | build_csharp.ps1, python/excel_backend.spec | PyInstaller (chạy trong python/, dist và build ở gốc) + dotnet publish, chép backend cạnh .exe | — |
| tests-py | python/tests/ | pytest/unittest với fake COM (fakes.py); fixtures/ chứa 6012.xlsx, Test.pdf; test_live_excel_e2e.py cần Excel thật | — |
| tests-cs | csharp/ExcelController.Ipc.Tests/, csharp/ExcelController.UI.Tests/ | xunit: RpcClient, framing, BusyGate, layout, BackendContractTests | — |

## Shared contracts
<!-- Bất cứ thứ gì nhiều chỗ cùng dùng. Sửa ở đây thì phải khai báo trong spec. -->

### HTTP APIs
Không có HTTP. Contract tương đương là JSON-RPC 2.0 qua stdin/stdout của sidecar (frame `Content-Length: N\r\n\r\n` + JSON UTF-8). Lỗi nghiệp vụ: `error.code = -32603`, `error.data = {code, step}`. Tên lệnh định nghĩa ở `python/backend/command_registry.py`, DTO phía C# ở `csharp/ExcelController.UI/Dto/SessionDto.cs`, đối chiếu bởi `csharp/ExcelController.UI.Tests/BackendContractTests.cs`.

| Method Path | Module | Defined by | Used by |
|---|---|---|---|
| session.open_file / get_sheet_names / switch_sheet / reload_sheets / copy_sheet / rename_sheet / prepare_copied_sheet / get_header_info | excel-session | command_registry | FileSection, SheetSection, CurrentInfoSection (get_header_info), MainForm (prepare_copied_sheet); `get_sheet_names` không còn UI gọi |
| session.poll | excel-session | command_registry | MainForm (timer 3s) |
| session.detach / session.close | excel-session | command_registry | detach qua sidecar.shutdown; close không có UI gọi |
| size.scan / size.get_column_map | excel-session, size-service | command_registry | SizeListSection |
| size.hide_rows / show_all / insert_missing_rows | excel-session | command_registry | không còn UI gọi từ F-013 (insert_missing_rows dùng nội bộ trong pdf.apply_import ?) |
| size.detect_duplicates / delete_duplicate_rows | duplicates | command_registry | MainForm (sau copy sheet) |
| quantity.allocate / auto_save / read_items_per_box | quantity-service | command_registry | SizeListSection |
| quantity.write / write_dialog / read_current | quantity-service | command_registry | không còn UI gọi từ F-013 |
| quantity.validate / compute_summary / read_total_qty | quantity-service | command_registry | không còn UI gọi từ F-013 |
| po.get_current / update / validate, color.get_current / update / validate | po-color | command_registry | không còn UI gọi từ F-013 (PO/Màu hiện qua session.get_header_info) |
| box.read_ranges / box.export (progress, start_from) | box-service | command_registry | ActionsSection (chỉ box.export) |
| pdf.parse / extract_text (progress) / check_ocr / apply_import (progress, start_from) | pdf-service | command_registry | ActionsSection (parse, apply_import); extract_text, check_ocr không còn UI gọi |
| config.get / set / get_dialog_geometry / save_dialog_geometry / get_last_dir / save_last_dir | configs | command_registry | FilterConfigSection, SizeFilterConfigDialog, FilePickerMemory; DialogGeometry (không còn dialog nào dùng) |
| sidecar.ping / version / shutdown | rpc-server | command_registry.build_handlers | MainForm, BackendConnection |
| notification `progress` {token, step, total, label} | rpc-server | rpc_server.serve | RpcClient.ProgressReceived → StepProgressDialog |

Mã lỗi `data.code`: NO_WORKBOOK, EXCEL_GONE, WORKBOOK_GONE, COMMAND_FAILED, COM_BUSY, INVALID_PO, INVALID_COLOR, NO_SIZE_SELECTED, NO_QUANTITY_ENTERED, NOT_A_NUMBER, OUT_OF_RANGE, LAYOUT_NOT_SCANNED, EXPORT_FAILED, EXPORT_STEP_FAILED, IMPORT_STEP_FAILED, UNKNOWN_CONFIG. Phía C# tự sinh: TIMEOUT, SIDECAR_GONE, SIDECAR_START_FAILED, BACKEND_NOT_FOUND, BAD_RESULT.

### Data (tables / collections)
Không có DB. Dữ liệu dùng chung là file config JSON và bố cục template packing list.

| Table | Key columns | Defined by | Written by | Read by |
|---|---|---|---|---|
| data/template_configs/size_filter_config.json | column, start_row, end_row, sheet_name | SizeFilterConfig | config.set | com-manager, quantity-writer, box-export, excel-session |
| data/template_configs/box_list_export_config.json | box_start_row, box_end_row, carton_count_row, po/color cell, max_rows_per_column, font | BoxListExportConfig | (tay) | box-export |
| data/template_configs/dialog_config.json | dialogs.<name>.{width,height,x,y}, last_dirs | DialogConfigManager | config.save_dialog_geometry, config.save_last_dir | C# Dialogs qua RPC |
| UiSettings (C#) | Width, Height, Left, Top, Maximized (file `ui_settings.json`) | csharp/ExcelController.UI/UiSettings.cs | MainForm | MainForm |
| Template packing list (sheet Excel) | dòng 14–18 header; 15/16 From/To Ctn; G18 công thức `/N` = pcs mỗi thùng; dữ liệu từ dòng 19; A = PO, E = màu, F = size, G… = cột thùng; cột "Tot QTY" chặn cuối; dòng "TOT QTY" ngay dưới size cuối | template_layout.py (6 hằng số) + viết cứng rải rác (xem BACKLOG) | com-manager, quantity-writer, po-color | mọi module COM |

### Events / queues / jobs
| Name | Producer | Consumers | Payload ref |
|---|---|---|---|
| Poll timer 3s | MainForm._pollTimer | session.poll → AppState.SetSizes / SetSheetNames | PollResult (SessionDto.cs) |
| Auto-save timer 10s (gate bận thì hẹn lại 1s; lỗi thì hẹn lại 10s) | SizeListSection._autoSaveTimer | quantity.allocate rồi quantity.auto_save, qua `TryEnterQuiet` | AutoSaveResult |
| Summary timer 300 ms (gom lần gõ) | SizeListSection._summaryTimer | quantity.allocate qua `TryEnterQuiet` → IBoxSummaryView | BoxSummaryResult |
| progress notification | sidecar (lệnh trong PROGRESS_METHODS) | StepProgressDialog | ProgressEventArgs |
| AppState.SizesChanged / ConnectionChanged / HeaderChanged / … | AppState | Sections | AppState.cs |
| BusyGate.BusyChanged | BusyGate | MainForm.ApplyBusy → ISection.SetBusy | BusyGate.cs |

### Shared FE components / stores
| Name | Path | Defined by | Used by |
|---|---|---|---|
| AppState | csharp/ExcelController.UI/AppState.cs | ui-csharp | mọi Section |
| BusyGate (một gate chung cho cả app) | csharp/ExcelController.UI/BusyGate.cs | ui-csharp | MainForm, mọi Section |
| SectionContext / SectionBase / ISection | csharp/ExcelController.UI/Sections/ | ui-csharp | mọi Section |
| ISizeSelection, IBoxSummaryView | csharp/ExcelController.UI/Sections/ | ui-csharp | ActionsSection, SizeListSection, BoxInfoSection |
| BackendConnection | csharp/ExcelController.UI/BackendConnection.cs | ui-csharp | MainForm, Sections, Dialogs |
| UiError (hiện qua UiMessage) | csharp/ExcelController.UI/UiError.cs | ui-csharp | Sections, Dialogs |
| UiTheme (màu, cỡ nút, padding, MonoFont) | csharp/ExcelController.UI/UiTheme.cs | ui-csharp (F-013) | mọi Section, Dialog |
| UiControls (Button/Caption/ValueLabel/Row/ToolTips, enum ButtonKind) — nơi duy nhất `new Button` | csharp/ExcelController.UI/UiControls.cs | ui-csharp (F-013) | mọi Section, Dialog |
| UiMessage (Info/Warn/Error/Confirm/AskSaveOnExit) — nơi duy nhất gọi MessageBox / TaskDialog | csharp/ExcelController.UI/UiMessage.cs | ui-csharp (F-013) | Sections, Dialogs, MainForm |
| DialogBase (Body, ButtonBar, AddField, SetButtons; form AutoSize, AutoScaleMode.Dpi) | csharp/ExcelController.UI/Dialogs/DialogBase.cs | ui-csharp (F-013) | SheetRenameDialog, SizeFilterConfigDialog, StepProgressDialog |
| FilePickerMemory, StepProgressDialog (+ShowResult) | csharp/ExcelController.UI/Dialogs/ | ui-csharp | FileSection, ActionsSection |
| DialogGeometry | csharp/ExcelController.UI/Dialogs/DialogGeometry.cs | ui-csharp | không còn nơi gọi từ F-013 |

## Architecture rules
- Hướng phụ thuộc: `csharp/ExcelController.UI` → `csharp/ExcelController.Ipc` → (process) → `python/backend/` → `python/excel_automation/`. Không đi ngược.
- `python/backend/` và `python/excel_automation/` không import tkinter hay UI (test canh quét đệ quy: python/tests/test_shared_config.py, python/tests/test_backend_packaging.py).
- Mọi lệnh COM chạy trên đúng một luồng (`ComWorker`); C# không gọi COM trực tiếp.
- Sidecar xử lý tuần tự từng request; stdout chỉ dành cho giao thức, log ra stderr và `logs/rpc_server.log`.
- UI C# không chứa nghiệp vụ: validate, tính thùng, dựng thông báo đều ở backend.
- Thêm lệnh mới: method trong mixin phù hợp ở `python/backend/session/` + dòng trong `COMMANDS` + DTO trong `SessionDto.cs` + ca trong `BackendContractTests`.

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
