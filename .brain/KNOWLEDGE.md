# Knowledge — bẫy và mẹo của repo này
<!-- Thứ KHÔNG hiển nhiên từ code mà người hay agent mới sẽ vấp: cách chạy local, test hay chập chờn, thứ tự bắt buộc, phụ thuộc ngầm, lệnh hay dùng.
     Mỗi mục 1–2 dòng: - [module] điều cần biết — bằng chứng (path hoặc lệnh) · nguồn · ngày
     Tối đa khoảng 80 mục. /sync gộp mục trùng và đánh dấu ?stale khi bằng chứng không còn.
     Quy ước code thuộc về CLAUDE.md. Bản đồ thuộc về SYSTEM.md. Lý do thuộc về DECISIONS.md.
     Ví dụ:
     - [test] `pnpm test` cần Redis chạy sẵn ở cổng 6379, thiếu thì treo 30 giây rồi fail khó hiểu — docker-compose.dev.yml · B-003 · 2026-11-14
-->

## Chạy và môi trường
- [env] Không có venv; Python là `%LOCALAPPDATA%\miniconda3\python.exe`. App C# tự tìm theo thứ tự `EXCELCTL_PYTHON` → miniconda → `python` trên PATH — ExcelController.UI/MainForm.cs:130 · brain-init · 2026-12-01
- [run] `dotnet run --project ExcelController.UI` tự spawn sidecar: BackendLocator đi ngược thư mục cha tìm `backend/excel_backend.exe` trước, rồi `backend/rpc_server.py` (chạy `python -m backend` tại thư mục đó) — ExcelController.Ipc/BackendLocator.cs · brain-init · 2026-12-01
- [run] Chỉ chạy trên Windows có cài Excel; `Dispatch("Excel.Application")` bám vào Excel đang mở của người dùng chứ không tạo instance riêng — excel_automation/excel_com_manager.py:70 · brain-init · 2026-12-01
- [paths] Chạy script: config và log nằm ở gốc repo. Chạy .exe: config ở `%APPDATA%/ExcelRealtimeController`, còn log sidecar lại nằm cạnh file exe — excel_automation/path_helper.py, backend/rpc_server.py:237 · brain-init · 2026-12-01
- [docs] CLAUDE.md còn mô tả `excel_realtime_controller.py`, `ui/excel_realtime_controller.py` và spec của nó là app chính; các file này đã bị xóa — tests/test_shared_config.py:88 · brain-init · 2026-12-01

## Test và build
- [test] `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest tests/ -q` chạy ~15 giây, không cần Excel (dùng fake COM). Trên working tree 2026-12-01: 550 pass, 6 fail ở `read_total_qty` và `_detect_scan_end_column` do code đang sửa dở, fake chưa cập nhật — tests/test_quantity_service.py, tests/test_size_service.py · brain-init · 2026-12-01
- [test] `dotnet test ExcelController.sln` 94 test, vài giây. `BackendContractTests` đối chiếu tên lệnh C# với `COMMANDS` — ExcelController.UI.Tests/BackendContractTests.cs · brain-init · 2026-12-01
- [test] `tests/test_backend_packaging.py` assert trên văn bản của `excel_backend.spec` (tên module, excludes). Đổi tên/di chuyển module backend hoặc sửa spec là phải sửa test này — tests/test_backend_packaging.py · brain-init · 2026-12-01
- [test] `tests/test_shared_config.py` đọc mọi file `backend/*.py` và cấm chuỗi `import tkinter`, `from ui` — tests/test_shared_config.py:79 · brain-init · 2026-12-01
- [build] `.\build_csharp.ps1` = PyInstaller `excel_backend.spec` → `dotnet publish` win-x64 self-contained → chép `dist/excel_backend/*` vào `dist/ExcelController/backend/`; script fail nếu còn file tkinter trong backend — build_csharp.ps1 · brain-init · 2026-12-01
- [build] Module mới trong `backend/` hoặc `excel_automation/` phải thêm vào `hiddenimports` của `excel_backend.spec`, không thì exe thiếu module — excel_backend.spec · brain-init · 2026-12-01
- [lint] Repo không có cấu hình lint/format/typecheck nào cho Python lẫn C# (không pyproject, ruff, .editorconfig) — gốc repo · brain-init · 2026-12-01

## Bẫy trong code
- [rpc] Timeout hai đầu khác nhau: C# cắt mọi lệnh ở 120s, Python cắt lệnh thường ở 100s (COM_BUSY) và không giới hạn với LONG_RUNNING_METHODS — ExcelController.Ipc/RpcClient.cs:32, backend/rpc_server.py:19,201 · brain-init · 2026-12-01
- [rpc] Sidecar xử lý tuần tự, kể cả `sidecar.ping`; job bị COM_BUSY bỏ vẫn chạy tiếp nếu đã bắt đầu — backend/rpc_server.py:64,198 · brain-init · 2026-12-01
- [ui] Cả app dùng một `BusyGate`. Poll 3s cũng giữ gate, và `TryEnter()` trả null thì thao tác bị bỏ qua im lặng (allocate, auto-save) — ExcelController.UI/BusyGate.cs, Sections/SizeListSection.cs:261,288 · brain-init · 2026-12-01
- [quantity] Ở chế độ phân thùng, backend ghi theo `session.allocation_result` (do `quantity.allocate` đặt trước đó) và bỏ qua số lượng gửi kèm lệnh ghi — backend/quantity_service.py:257,269 · brain-init · 2026-12-01
- [quantity] Chế độ ghi thường không có column_map: cột = 6 + vị trí của size trong danh sách đang chọn — excel_automation/size_quantity_display_manager.py:93 · brain-init · 2026-12-01
- [com] `scan_sizes()` mặc định `fix_decimals=True` nên có GHI vào sheet (làm tròn size lẻ), và được `session.poll` gọi mỗi 3s — excel_automation/excel_com_manager.py:243, backend/excel_session.py:622 · brain-init · 2026-12-01
- [com] `find_last_data_row` dừng ở ô trống đầu tiên; `detect_end_row` dò theo cột A, còn chèn dòng dò theo cột size — excel_automation/utils.py:44, excel_com_manager.py:202,506 · brain-init · 2026-12-01
- [com] `bulk_mode` luôn bật lại `ScreenUpdating=True` khi thoát, nên lồng nhau thì lớp ngoài mất tác dụng; `clear_quantity_columns` và `format_header_row_no_decimal` còn dùng kiểu thủ công cũ, ép Calculation về Automatic — excel_automation/com_state.py:70, excel_com_manager.py:705-773 · brain-init · 2026-12-01
- [com] `_cleanup_on_error` và `close()` gọi `excel_app.Quit()` trong khi `DisplayAlerts=False` — excel_automation/excel_com_manager.py:83,799,837 · brain-init · 2026-12-01
- [template] Vị trí template viết cứng ở nhiều module (dòng 14–18, 15/16, 18, 19; cột 7, 38, 39, 51, 52, 59); `POUpdateManager` nhận config nhưng không dùng; đổi cột size khỏi F trong config sẽ không chạy đúng — backend/quantity_service.py:11-15, backend/size_service.py:12-15, excel_com_manager.py:19-21,663 · brain-init · 2026-12-01
- [config] `SizeFilterConfig`, `UIConfig`, `DialogConfigManager` dùng `DEFAULT_CONFIG.copy()` nông: sửa giá trị là sửa luôn mặc định của class — excel_automation/size_filter_config.py:35, ui/ui_config.py:65 · brain-init · 2026-12-01
- [config] `config.set` gọi setter theo thứ tự key, mỗi setter tự lưu và tự kiểm tra start_row < end_row hiện tại — backend/excel_session.py:573, excel_automation/size_filter_config.py:76 · brain-init · 2026-12-01
- [import] `backend/rpc_server.py` chứa `RpcError` và `SIDECAR_VERSION` mà các module backend khác import; khối `__main__` cố ý import lại chính nó để tránh hai bản class `RpcError` — backend/rpc_server.py:296 · brain-init · 2026-12-01

## Khác
- [repo] Git đang track file dữ liệu khách ở gốc (`0009013439.pdf`, `6012.xlsx`, `Book1.xlsx`, `Book2.xlsx`, `Test.pdf`, một PO PDF); `.gitignore` không chặn `*.xlsx`/`*.pdf` ở gốc — `git ls-files` · brain-init · 2026-12-01
- [tools] context-engine `codebase-retrieval` có thể trả rỗng do worker tranh LOCK RocksDB; subagent trong phiên 2026-12-01 không nạp được auggie-local và bị treo — phiên brain-init · 2026-12-01
