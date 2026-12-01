# Knowledge — bẫy và mẹo của repo này
<!-- Thứ KHÔNG hiển nhiên từ code mà người hay agent mới sẽ vấp: cách chạy local, test hay chập chờn, thứ tự bắt buộc, phụ thuộc ngầm, lệnh hay dùng.
     Mỗi mục 1–2 dòng: - [module] điều cần biết — bằng chứng (path hoặc lệnh) · nguồn · ngày
     Tối đa khoảng 80 mục. /sync gộp mục trùng và đánh dấu ?stale khi bằng chứng không còn.
     Quy ước code thuộc về CLAUDE.md. Bản đồ thuộc về SYSTEM.md. Lý do thuộc về DECISIONS.md.
     Ví dụ:
     - [test] `pnpm test` cần Redis chạy sẵn ở cổng 6379, thiếu thì treo 30 giây rồi fail khó hiểu — docker-compose.dev.yml · B-003 · 2026-11-14
-->

## Chạy và môi trường
- [env] Không có venv; Python là `%LOCALAPPDATA%\miniconda3\python.exe`. App C# tự tìm theo thứ tự `EXCELCTL_PYTHON` → miniconda → `python` trên PATH — csharp/ExcelController.UI/MainForm.cs:130 · brain-init · 2026-12-01
- [run] `dotnet run --project csharp/ExcelController.UI` tự spawn sidecar: BackendLocator đi ngược thư mục cha tìm `backend/excel_backend.exe` trước, rồi `python/backend/rpc_server.py` (chạy `python -m backend` với thư mục làm việc `<gốc>/python`) — csharp/ExcelController.Ipc/BackendLocator.cs:29 · F-012 · 2026-12-01
- [run] Chỉ chạy trên Windows có cài Excel; `Dispatch("Excel.Application")` bám vào Excel đang mở của người dùng chứ không tạo instance riêng — python/excel_automation/com/excel_com_manager.py:70 · brain-init · 2026-12-01
- [paths] Chạy script: config và log nằm ở gốc repo. Chạy .exe: config ở `%APPDATA%/ExcelRealtimeController`, còn log sidecar lại nằm cạnh file exe — python/excel_automation/config/path_helper.py, python/backend/rpc_server.py, com_worker.py (dòng cũ rpc_server.py:237) · brain-init · 2026-12-01

## Test và build
- [test] `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests -q` chạy được từ gốc repo, ~15 giây, 519 pass; gồm cả `test_live_excel_e2e.py` (tự bỏ qua khi không có Excel hoặc đặt `EXCELCTL_SKIP_LIVE=1`; test này `Quit()` Excel nên đừng chạy khi đang mở file thật) — python/tests/test_live_excel_e2e.py:15 · F-012 · 2026-12-01
- [test] `dotnet test csharp/ExcelController.sln` 94 test, vài giây. `BackendContractTests` đối chiếu tên lệnh C# với `COMMANDS` — csharp/ExcelController.UI.Tests/BackendContractTests.cs · brain-init · 2026-12-01
- [test] `python/tests/test_backend_packaging.py` assert trên văn bản của `python/excel_backend.spec` (tên module, excludes). Đổi tên/di chuyển module backend hoặc sửa spec là phải sửa test này — python/tests/test_backend_packaging.py · brain-init · 2026-12-01
- [test] `python/tests/test_shared_config.py` và `test_backend_packaging.py` quét đệ quy `python/backend/**/*.py`, cấm `import tkinter`, `from ui` — python/tests/test_shared_config.py:76 · F-012 · 2026-12-01
- [build] `.\build_csharp.ps1` = PyInstaller `python/excel_backend.spec` → `dotnet publish` win-x64 self-contained → chép `dist/excel_backend/*` vào `dist/ExcelController/backend/`; script fail nếu còn file tkinter trong backend — build_csharp.ps1 · brain-init · 2026-12-01
- [build] Module mới trong `python/backend/` hoặc `python/excel_automation/` phải thêm vào `hiddenimports` của `python/excel_backend.spec`, không thì exe thiếu module — python/excel_backend.spec · brain-init · 2026-12-01
- [lint] Repo không có cấu hình lint/format/typecheck nào cho Python lẫn C# (không pyproject, ruff, .editorconfig) — gốc repo · brain-init · 2026-12-01

- [test-cs] Test UI chạy control WinForms trên nhiều luồng STA song song: component static dùng chung (ToolTip) làm `dotnet test` treo vô hạn, nên `UiControls.ToolTips` là `[ThreadStatic]`. Tìm test treo bằng `dotnet test ... --blame-hang --blame-hang-timeout 60s`, và ghi output ra file thay vì pipe vào `head` — csharp/ExcelController.UI/UiControls.cs:15 · F-013 S6 · 2026-12-01
- [test-cs] `UiConsistencyTests` coi nút chính là đúng các Button nằm trong `ActionsSection` (2 nút) và đòi mọi nút khác trên MainForm cùng một chiều cao, mnemonic `&` không trùng (đang dùng C T S N I H B L P X); `FileSection` phải có đúng 1 Label — csharp/ExcelController.UI.Tests/UiConsistencyTests.cs · F-013 S1 · 2026-12-01

## Bẫy trong code
- [rpc] Timeout hai đầu khác nhau: C# cắt mọi lệnh ở 120s, Python cắt lệnh thường ở 100s (COM_BUSY) và không giới hạn với LONG_RUNNING_METHODS — csharp/ExcelController.Ipc/RpcClient.cs:32, python/backend/rpc_server.py, com_worker.py (dòng cũ rpc_server.py:19,201) · brain-init · 2026-12-01
- [rpc] Sidecar xử lý tuần tự, kể cả `sidecar.ping`; job bị COM_BUSY bỏ vẫn chạy tiếp nếu đã bắt đầu — python/backend/rpc_server.py, com_worker.py (dòng cũ rpc_server.py:64,198) · brain-init · 2026-12-01
- [ui] Cả app dùng một `BusyGate`. Poll 3s cũng giữ gate, và `TryEnter()` trả null thì thao tác bị bỏ qua im lặng (allocate, auto-save) — csharp/ExcelController.UI/BusyGate.cs, Sections/SizeListSection.cs:261,288 · brain-init · 2026-12-01
- [quantity] Ở chế độ phân thùng, backend ghi theo `session.allocation_result` (do `quantity.allocate` đặt trước đó) và bỏ qua số lượng gửi kèm lệnh ghi — python/backend/quantity_service.py:257,269 · brain-init · 2026-12-01
- [quantity] Chế độ ghi thường không có column_map: cột = 6 + vị trí của size trong danh sách đang chọn — python/excel_automation/quantity/size_quantity_display_manager.py:93 · brain-init · 2026-12-01
- [com] `scan_sizes()` mặc định `fix_decimals=True` nên có GHI vào sheet (làm tròn size lẻ), và được `session.poll` gọi mỗi 3s — python/excel_automation/com/excel_com_manager.py:243, python/backend/session/ (dòng cũ excel_session.py:622) · brain-init · 2026-12-01
- [com] `find_last_data_row` dừng ở ô trống đầu tiên; `detect_end_row` dò theo cột A, còn chèn dòng dò theo cột size — python/excel_automation/sheet_utils.py:44, python/excel_automation/com/excel_com_manager.py:202,506 · brain-init · 2026-12-01
- [com] `bulk_mode` luôn bật lại `ScreenUpdating=True` khi thoát, nên lồng nhau thì lớp ngoài mất tác dụng; `clear_quantity_columns` và `format_header_row_no_decimal` còn dùng kiểu thủ công cũ, ép Calculation về Automatic — python/excel_automation/com/com_state.py:70, python/excel_automation/com/excel_com_manager.py:705-773 · brain-init · 2026-12-01
- [com] `_cleanup_on_error` và `close()` gọi `excel_app.Quit()` trong khi `DisplayAlerts=False` — python/excel_automation/com/excel_com_manager.py:83,799,837 · brain-init · 2026-12-01
- [template] Vị trí template viết cứng ở nhiều module (dòng 14–18, 15/16, 18, 19; cột 7, 38, 39, 51, 52, 59); `POUpdateManager` nhận config nhưng không dùng; đổi cột size khỏi F trong config sẽ không chạy đúng — python/backend/quantity_service.py:11-15, python/backend/size_service.py:12-15, python/excel_automation/com/excel_com_manager.py:19-21,663 · brain-init · 2026-12-01
- [config] `SizeFilterConfig`, `DialogConfigManager` dùng `DEFAULT_CONFIG.copy()` nông: sửa giá trị là sửa luôn mặc định của class — python/excel_automation/config/size_filter_config.py:35 · brain-init · 2026-12-01
- [config] `config.set` gọi setter theo thứ tự key, mỗi setter tự lưu và tự kiểm tra start_row < end_row hiện tại — python/backend/session/ (dòng cũ excel_session.py:573,) python/excel_automation/config/size_filter_config.py:76 · brain-init · 2026-12-01
- [import] `RpcError`, `SIDECAR_VERSION` ở `python/backend/errors.py`; `ComWorker` và hằng số retry ở `com_worker.py` (test patch `backend.com_worker.MAX_RETRY_SECONDS`); `rpc_server` vẫn re-export `RpcError` — python/backend/errors.py:6 · F-012 · 2026-12-01

- [ui] `AppState.SetHeader` không phát `WorkbookChanged`; PO/Màu vẽ lại qua `HeaderChanged`. Handler của AppState có thể chạy trước khi control có Handle → dùng `SectionBase.OnUiThread` — csharp/ExcelController.UI/AppState.cs, Sections/SectionBase.cs:73 · F-013 S4 · 2026-12-01
- [ui] `DialogBase` đặt `AutoSize` cho form: dialog con xếp nội dung vào `Body`, không đặt `ClientSize`. Section một dòng gọi `UseAutoHeight()`; `SizeListSection` và `BoxInfoSection` thì không (chúng lấp đầy hàng) — csharp/ExcelController.UI/Dialogs/DialogBase.cs, Sections/SectionBase.cs:67 · F-013 S3, S7 · 2026-12-01
- [ui] Lưu tự động gọi `quantity.allocate` rồi `quantity.auto_save` trong cùng một lease; gõ chen giữa hai lệnh thì `_editVersion` lệch và lần lưu được hẹn lại (khớp sau cùng, không phải luôn khớp). `RunImportAsync` phải gọi `DiscardPendingEdits` trước `pdf.apply_import` và `WorkbookChanged` TRƯỚC `ShowResult`, nếu không lần lưu đang chờ ghi số cũ đè lên dữ liệu vừa nhập — csharp/ExcelController.UI/Sections/SizeListSection.cs, ActionsSection.cs · F-013 verifier · 2026-12-01
- [ui] `session.rename_sheet` đổi `State.CurrentSheet` nhưng không gọi `SheetChanged` (vẫn là sheet đó): đừng dùng tên sheet để nhận biết ngữ cảnh đã đổi — csharp/ExcelController.UI/Sections/SheetSection.cs:192 · F-013 verifier vòng 2 · 2026-12-01
- [edit] `csharp/ExcelController.UI/Dto/SessionDto.cs` là LF, các file UI khác CRLF; Write/Edit nhiều dòng làm rơi CR → chuẩn hóa lại bằng sed (bỏ CR cuối dòng rồi thêm lại). `sed -i` với mẫu kết thúc `\r$` không khớp trong Git Bash — F-013 S3, S5 · 2026-12-01

- [ui] Section dùng `UseAutoHeight()` thì panel con cũng phải `AutoSize` và RowStyle `AutoSize`; TableLayoutPanel `Dock=Fill` với hàng `Percent 100` co về cao 0 và nút biến mất (FileSection, FilterConfigSection sau F-013). `MainFormLayoutTests.EveryButtonIsFullyVisibleInsideItsSection` canh việc này — csharp/ExcelController.UI/Sections/FileSection.cs:27 · sửa nhanh sau F-013 · 2026-12-01

## Khác
- [env] `python3` trong Git Bash trỏ tới stub WindowsApps và treo; luôn gọi `"$LOCALAPPDATA/miniconda3/python.exe"` — F-012 S1 · 2026-12-01
- [edit] File trong working tree là CRLF (autocrlf=true); script Python chạy qua heredoc bash làm hỏng chuỗi escape (`\r\n`, `\b`) — sửa file chứa escape bằng Edit hoặc script ghi ra file, không bằng heredoc — F-012 S5, S9 · 2026-12-01
- [settings] `import excel_automation.config.settings` không còn tự tạo `data/*` và `logs/`; `rpc_server` tự tạo `logs/` — python/backend/rpc_server.py:143 · F-012 S2 · 2026-12-01
- [log] Tên logger đổi sau khi tách file: `backend.rpc_server` → `backend.com_worker`, `backend.excel_session` → `backend.session.*` (ảnh hưởng khi lọc log) — F-012 verifier · 2026-12-01
- [session] `ExcelSession` chỉ là lớp ghép mixin, `SessionCore` là lớp duy nhất có `__init__`; `_SessionSheetOps` nằm ở `session/pdf.py` — python/backend/excel_session.py · F-012 S6 · 2026-12-01
- [repo] File `*.xlsx`, `*.xls`, `*.pdf` ở gốc repo bị `.gitignore` chặn (dữ liệu khách); file mẫu cho test nằm ở `python/tests/fixtures/` — .gitignore · F-012 · 2026-12-01
- [tools] context-engine `codebase-retrieval` có thể trả rỗng do worker tranh LOCK RocksDB; subagent trong phiên 2026-12-01 không nạp được auggie-local và bị treo — phiên brain-init · 2026-12-01
