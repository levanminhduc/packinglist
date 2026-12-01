# System map
<!-- Bản đồ sống của hệ thống. Orchestrator đọc file này trước mọi việc có đụng tới contract.
     /brain-init dựng lần đầu; /go cập nhật khi đóng việc; /sync cập nhật theo các commit không đi qua /go.
     Giữ dạng bảng, mỗi mục một dòng. Lý do nằm ở DECISIONS.md, mẹo nằm ở KNOWLEDGE.md. -->

Status: READY
Last updated: 2026-12-01 by /brain-init
Synced at commit: 4573a84

Ghi chú: bản đồ dựng trên working tree của nhánh `refactor/csharp-ui-sidecar`, đang có 11 file sửa chưa commit (backend/, excel_automation/, tests/). Dấu `?` = chưa đọc kỹ.

## Modules
| Module | Path | Trách nhiệm (1 dòng) | Owner |
|---|---|---|---|
| ui-csharp | ExcelController.UI/ | App WinForms chính: MainForm, Sections/ (mỗi vùng màn hình một file), Dialogs/, AppState, BusyGate, UiSettings | F-001..F-009 |
| ipc-csharp | ExcelController.Ipc/ | Transport JSON-RPC: MessageFraming, RpcClient, PythonSidecar (spawn process), BackendLocator | F-010 |
| rpc-server | backend/rpc_server.py | Vòng serve Content-Length, ComWorker (1 luồng COM + retry khi Excel bận), RpcError, logging | F-010 |
| command-registry | backend/command_registry.py | Bảng tên lệnh RPC → method của ExcelSession; PROGRESS_METHODS, LONG_RUNNING_METHODS | F-010 |
| excel-session | backend/excel_session.py | Trạng thái phiên (manager, size_column_map, allocation_result, items_per_box) và mọi handler lệnh | F-001..F-009 |
| quantity-service | backend/quantity_service.py | Validate/parse số lượng, đọc items-per-box (G18) và Tot QTY, điều phối ghi số lượng, dựng thông báo | F-004 |
| size-service | backend/size_service.py | Đọc layout cột thùng ↔ size của sheet (column_map, scan_ok) | F-003 |
| box-service | backend/box_service.py | Phiên xuất Box List theo bước, chạy lại được từ bước lỗi | F-006 |
| pdf-service | backend/pdf_service.py | Phiên import PO từ PDF theo bước (chèn dòng, PO, màu, số lượng, ẩn dòng) | F-007 |
| com-manager | excel_automation/excel_com_manager.py | Điều khiển Excel sống qua COM: mở file, sheet, quét size, ẩn/hiện dòng, chèn dòng/cột, clear | F-001..F-003 |
| com-state | excel_automation/com_state.py | `bulk_mode` (ScreenUpdating/Calculation), `force_interactive`, `restore_state` | — |
| quantity-writer | excel_automation/size_quantity_display_manager.py | Đọc/ghi ô số lượng theo size (chế độ thường và chế độ phân thùng) | F-004 |
| carton-allocation | excel_automation/carton_allocation_calculator.py, box_column_planner.py | Tính thùng nguyên/thùng ghép và gán cột thùng ? | F-004 |
| box-columns | excel_automation/box_column_scanner.py | Quét dải thùng (dòng 15/16/18) và layout size theo cột ? | F-003, F-006 |
| box-export | excel_automation/box_list_export_manager.py, box_list_export_config.py | Đọc dải thùng, gộp size ghép, tạo sheet danh sách thùng, clipboard, kiểm tra thiếu số thùng | F-006 |
| po-color | excel_automation/po_update_manager.py, color_code_update_manager.py | Đọc/ghi PO (cột A) và mã màu (cột E) hàng loạt | F-005 |
| duplicates | excel_automation/duplicate_size_detector.py | Tìm và xóa dòng size trùng | F-008 |
| pdf | excel_automation/pdf_po_parser.py, pdf_text_extractor.py | Trích text PDF (pdfplumber / liteparse / OCR) và parse PO, màu, size-số lượng ? | F-007 |
| configs | excel_automation/size_filter_config.py, dialog_config_manager.py, path_helper.py | Config JSON và đường dẫn 2 chế độ (script: gốc repo; exe: %APPDATA%/ExcelRealtimeController) | F-009 |
| utils | excel_automation/utils.py | normalize_size_value, get_size_sort_key, find_last_data_row, find_size_insert_row, tiện ích file | — |
| settings | config/settings.py | Đọc .env (thư mục data, log, cấu hình OCR) | — |
| viewer-tk (legacy) | excel_viewer.py, ui/ | Viewer tkinter chỉ đọc + size_filter dialog; không thuộc app C# | — |
| generic-excel (legacy) | excel_automation/reader.py, writer.py, formatter.py, processor.py, validator.py, validation_rules.py, size_filter.py, pdf_reader.py | Khung Excel/pandas chung từ đời đầu; sidecar không dùng (processor, pdf_reader không ai import) | — |
| cli-scripts (legacy) | main.py, scripts/ | Menu CLI và script batch chung, không liên quan nghiệp vụ packing list | — |
| build | build_csharp.ps1, excel_backend.spec | PyInstaller cho sidecar + dotnet publish, chép backend cạnh .exe | — |
| tests-py | tests/ | pytest/unittest với fake COM (tests/fakes.py); test_live_excel_e2e.py cần Excel thật ? | — |
| tests-cs | ExcelController.Ipc.Tests/, ExcelController.UI.Tests/ | xunit: RpcClient, framing, BusyGate, layout, BackendContractTests | — |

## Shared contracts
<!-- Bất cứ thứ gì nhiều chỗ cùng dùng. Sửa ở đây thì phải khai báo trong spec. -->

### HTTP APIs
Không có HTTP. Contract tương đương là JSON-RPC 2.0 qua stdin/stdout của sidecar (frame `Content-Length: N\r\n\r\n` + JSON UTF-8). Lỗi nghiệp vụ: `error.code = -32603`, `error.data = {code, step}`. Tên lệnh định nghĩa ở `backend/command_registry.py`, DTO phía C# ở `ExcelController.UI/Dto/SessionDto.cs`, đối chiếu bởi `ExcelController.UI.Tests/BackendContractTests.cs`.

| Method Path | Module | Defined by | Used by |
|---|---|---|---|
| session.open_file / get_sheet_names / switch_sheet / reload_sheets / copy_sheet / rename_sheet / prepare_copied_sheet / get_header_info | excel-session | command_registry | FileSection, SheetSection, CurrentInfoSection ? |
| session.poll | excel-session | command_registry | MainForm (timer 3s) |
| session.detach / session.close | excel-session | command_registry | detach qua sidecar.shutdown; close chưa thấy C# gọi |
| size.scan / size.get_column_map | excel-session, size-service | command_registry | SizeListSection |
| size.hide_rows / show_all / insert_missing_rows | excel-session | command_registry | ActionsSection ? |
| size.detect_duplicates / delete_duplicate_rows | duplicates | command_registry | MainForm (sau copy sheet) |
| quantity.allocate / auto_save / read_items_per_box | quantity-service | command_registry | SizeListSection |
| quantity.write / write_dialog / read_current | quantity-service | command_registry | ActionsSection, SizeQuantityInputDialog |
| quantity.validate / compute_summary / read_total_qty | quantity-service | command_registry | ? |
| po.get_current / update / validate, color.get_current / update / validate | po-color | command_registry | ActionsSection ?, CurrentInfoSection ? |
| box.read_ranges / box.export (progress, start_from) | box-service | command_registry | ActionsSection |
| pdf.parse / extract_text (progress) / check_ocr / apply_import (progress, start_from) | pdf-service | command_registry | PdfReaderDialog, ActionsSection ? |
| config.get / set / get_dialog_geometry / save_dialog_geometry / get_last_dir / save_last_dir | configs | command_registry | FilterConfigSection, DialogGeometry, FilePickerMemory |
| sidecar.ping / version / shutdown | rpc-server | command_registry.build_handlers | MainForm, BackendConnection |
| notification `progress` {token, step, total, label} | rpc-server | rpc_server.serve | RpcClient.ProgressReceived → StepProgressDialog |

Mã lỗi `data.code`: NO_WORKBOOK, EXCEL_GONE, WORKBOOK_GONE, COMMAND_FAILED, COM_BUSY, INVALID_PO, INVALID_COLOR, NO_SIZE_SELECTED, NO_QUANTITY_ENTERED, NOT_A_NUMBER, OUT_OF_RANGE, LAYOUT_NOT_SCANNED, EXPORT_FAILED, EXPORT_STEP_FAILED, IMPORT_STEP_FAILED, UNKNOWN_CONFIG. Phía C# tự sinh: TIMEOUT, SIDECAR_GONE, SIDECAR_START_FAILED, BACKEND_NOT_FOUND, BAD_RESULT.

### Data (tables / collections)
Không có DB. Dữ liệu dùng chung là file config JSON và bố cục template packing list.

| Table | Key columns | Defined by | Written by | Read by |
|---|---|---|---|---|
| data/template_configs/size_filter_config.json | column, start_row, end_row, sheet_name | SizeFilterConfig | config.set, ui/ (legacy) | com-manager, quantity-writer, box-export, excel-session |
| data/template_configs/box_list_export_config.json | box_start_row, box_end_row, carton_count_row, po/color cell, max_rows_per_column, font | BoxListExportConfig | (tay) | box-export |
| data/template_configs/dialog_config.json | dialogs.<name>.{width,height,x,y}, last_dirs | DialogConfigManager | config.save_dialog_geometry, config.save_last_dir | C# Dialogs qua RPC, ui/ (legacy) |
| config/ui_config.json | window, table, theme, recent_files, last_directories | ui/ui_config.py | viewer-tk | viewer-tk |
| UiSettings (C#) | Width, Height, Left, Top, Maximized, LastFilePath; vị trí file ? | ExcelController.UI/UiSettings.cs | MainForm | MainForm |
| data/template_configs/packing_list_mapping.json, data/validation_rules/packing_list_rules.json | ? | generic-excel (legacy) | — | validator ? |
| Template packing list (sheet Excel) | dòng 14–18 header; 15/16 From/To Ctn; G18 công thức `/N` = pcs mỗi thùng; dữ liệu từ dòng 19; A = PO, E = màu, F = size, G… = cột thùng; cột "Tot QTY" chặn cuối; dòng "TOT QTY" ngay dưới size cuối | viết cứng rải rác (xem BACKLOG) | com-manager, quantity-writer, po-color | mọi module COM |

### Events / queues / jobs
| Name | Producer | Consumers | Payload ref |
|---|---|---|---|
| Poll timer 3s | MainForm._pollTimer | session.poll → AppState.SetSizes / SetSheetNames | PollResult (SessionDto.cs) |
| Auto-save timer 10s | SizeListSection._autoSaveTimer | quantity.auto_save | AutoSaveResult |
| progress notification | sidecar (lệnh trong PROGRESS_METHODS) | StepProgressDialog | ProgressEventArgs |
| AppState.SizesChanged / ConnectionChanged / … | AppState | Sections | AppState.cs |
| BusyGate.BusyChanged | BusyGate | MainForm.ApplyBusy → ISection.SetBusy | BusyGate.cs |

### Shared FE components / stores
| Name | Path | Defined by | Used by |
|---|---|---|---|
| AppState | ExcelController.UI/AppState.cs | ui-csharp | mọi Section |
| BusyGate (một gate chung cho cả app) | ExcelController.UI/BusyGate.cs | ui-csharp | MainForm, mọi Section |
| SectionContext / SectionBase / ISection | ExcelController.UI/Sections/ | ui-csharp | mọi Section |
| ISizeSelection, IBoxSummaryView | ExcelController.UI/Sections/ | ui-csharp | ActionsSection, SizeListSection, BoxInfoSection |
| BackendConnection | ExcelController.UI/BackendConnection.cs | ui-csharp | MainForm, Sections, Dialogs |
| UiError | ExcelController.UI/UiError.cs | ui-csharp | Sections |
| DialogGeometry, FilePickerMemory, StepProgressDialog | ExcelController.UI/Dialogs/ | ui-csharp | Dialogs, ActionsSection ? |

## Architecture rules
- Hướng phụ thuộc: `ExcelController.UI` → `ExcelController.Ipc` → (process) → `backend/` → `excel_automation/` → `config/`. Không đi ngược.
- `backend/` và `excel_automation/` không import tkinter hay `ui/` (có test canh: tests/test_shared_config.py, tests/test_backend_packaging.py).
- Mọi lệnh COM chạy trên đúng một luồng (`ComWorker`); C# không gọi COM trực tiếp.
- Sidecar xử lý tuần tự từng request; stdout chỉ dành cho giao thức, log ra stderr và `logs/rpc_server.log`.
- UI C# không chứa nghiệp vụ: validate, tính thùng, dựng thông báo đều ở backend.
- Thêm lệnh mới: method trong `ExcelSession` + dòng trong `COMMANDS` + DTO trong `SessionDto.cs` + ca trong `BackendContractTests`.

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
